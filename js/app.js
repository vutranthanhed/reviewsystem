/**
 * LEVMS v2.3 — Complete Alpine.js Application Store
 * Includes Smart Excel Auto-Schema & Multi-Author Importer + Template Downloader
 */
document.addEventListener('alpine:init', () => {
  Alpine.data('levmsApp', () => ({
    config: window.LEVMS_CONFIG,
    loading: false,
    loadingMessage: 'Loading...',
    banner: { type: '', text: '' },

    // Navigation & Auth State
    activeTopView: 'PUBLIC', // 'PUBLIC' | 'LOGIN' | 'DECLINE_PROMPT' | 'EDITOR' | 'AUTHOR' | 'REVIEWER'
    workspace: null,
    mailQuotaRemaining: null,

    // Sign-In State (Password Default for Admin/Editors + OTP Fallback)
    authForm: {
      mode: 'PASSWORD',
      email: '',
      password: '',
      otp: '',
      otpStep: false
    },

    // Account Password & Global Portal Base URL Modal
    accountModal: {
      open: false,
      newPassword: '',
      confirmPassword: '',
      frontendUrl: ''
    },

    // Zero-Login One-Click Decline Prompt State
    declinePrompt: {
      rawToken: '',
      altSuggestions: '',
      completed: false
    },

    // Public Hub & Dynamic Abstract Form State
    publicBooks: [],
    selectedPublicBook: null,
    publicAbsForm: {
      renderedAt: 0,
      websiteUrl: '',
      corrAuthorName: '',
      corrAuthorEmail: '',
      chapterTitle: '',
      customFields: {},
      privacyAccepted: false,
      submittedSuccessId: ''
    },

    // Editor Workspace State
    editorBooks: [],
    activeBookId: '',
    editorSubTab: 'SETTINGS',
    workflowPane: 'ABSTRACTS',
    expandedMsId: '',

    // Book Form State
    isCreatingBook: false,
    bookForm: {
      bookId: '',
      bookCode: '',
      bookCodeLocked: false,
      title: '',
      visibility: 'UNLISTED',
      senderName: '',
      privacyNotice: 'Personal data submitted in this form is used solely for editorial evaluation of this volume.',
      subtitleDescription: ''
    },

    // Public Template Upload State
    tplUpload: { label: '', file: null },

    // Co-Editors State
    bookCoEditors: [],
    coEditorForm: { email: '', fullName: '', affiliation: '' },

    // Dynamic Form Builders State
    builderFields: [],
    builderDirty: false,

    // Email Templates State
    emailTemplatesScope: 'BOOK',
    emailTemplates: [],
    editingTemplate: null,

    // Abstracts, Co-Editor Reviews, Smart Excel Importer & Lead Editor Triage State
    bookAbstracts: [],
    abstractStatusFilter: 'ALL',
    expandedAbstractId: '',
    absReviewDraft: {
      recommendation: 'RECOMMEND_INVITE',
      commentsToAuthor: '',
      internalNotes: ''
    },
    excelImportModal: {
      open: false,
      filename: '',
      headers: [],
      rawRows: [],
      markReceiptPending: false,
      skipDuplicates: true,
      replaceDefaultSchemaIfEmpty: true,
      duplicateRowNumbers: [],
      columnMap: { chapterTitle: '', corrAuthorName: '', corrAuthorEmail: '', custom: {} },
      authorGrouping: {
        detected: false,
        enabled: false,
        slotNumbers: [],
        slots: {},
        contributorsFieldId: '',
        biosFieldId: ''
      },
      autoCreateFields: []
    },
    triageModal: {
      open: false,
      mode: 'ABSTRACT_INVITE',
      abstractId: '',
      corrAuthorName: '',
      corrAuthorEmail: '',
      chapterTitle: '',
      manuscriptDueDate: '',
      decisionCommentsToAuthor: '',
      coEditorSummary: [],
      cc: '',
      subject: '',
      body: ''
    },

    // Manuscripts, Reviews & Decisions State
    bookManuscripts: [],
    coiAssignModal: { open: false, submissionId: '', handlingEditorEmail: '' },
    extendModal: { open: false, submissionId: '', manuscriptDueDate: '' },
    reviewerInviteModal: {
      open: false,
      submissionId: '',
      chapterTitle: '',
      version: 1,
      reviewerName: '',
      reviewerEmail: '',
      reviewerAffiliation: '',
      acceptDueDate: '',
      reviewDueDate: '',
      cc: '',
      subject: '',
      body: ''
    },
    reviewerExtendModal: {
      open: false,
      reviewId: '',
      reviewerName: '',
      reviewerEmail: '',
      status: '',
      acceptDueDate: '',
      reviewDueDate: ''
    },
    decisionModal: {
      open: false,
      submissionId: '',
      chapterTitle: '',
      version: 1,
      corrAuthorEmail: '',
      decision: 'MINOR_REVISION',
      manuscriptDueDate: '',
      availableTrackedReviews: [],
      attachReviewIds: [],
      cc: '',
      subject: '',
      body: ''
    },
    auditLogs: [],
    auditSearch: '',

    // Author Portal State
    mySubmissions: [],
    activeAuthorSubId: '',
    authorUploadForm: {
      chapterTitle: '',
      abstractText: '',
      keywords: '',
      coAuthors: [],
      declarations: {
        coi: { choice: 'NO', details: '' },
        funding: { choice: 'NO', details: '' },
        aiUse: { choice: 'NO', details: '' },
        ethics: { choice: 'NO', details: '' },
        copyright: { choice: 'NO', details: '' }
      },
      anonymityConfirmed: false,
      trackedChangesWarning: false,
      trackedChangesAcceptedOverride: false,
      scrubbedFiles: { blind: null, titlePage: null, response: null, checklist: null }
    },

    // Reviewer Portal State
    myReviews: [],
    activeReviewId: '',
    reviewForm: {
      customCriteria: {},
      recommendation: '',
      commentsToAuthor: '',
      commentsToEditor: '',
      trackedFile: null
    },
    portalDeclineNotes: '',

    // Generic Preview & Send Email Modal
    emailModal: {
      open: false,
      bookId: '',
      targetId: '',
      to: '',
      cc: '',
      subject: '',
      body: '',
      onSentCallback: null
    },

    async init() {
      this.clearBanner();
      const params = new URLSearchParams(window.location.search);
      const magicToken = params.get('token');
      const target = params.get('target') || '';
      const directBookRef = params.get('book');

      if (magicToken && target === 'review_decline') {
        this.declinePrompt = { rawToken: magicToken, altSuggestions: '', completed: false };
        this.activeTopView = 'DECLINE_PROMPT';
        window.history.replaceState({}, document.title, window.location.pathname);
        return;
      }

      if (magicToken && target === 'review_accept') {
        await this.consumeOneClickReviewAccept(magicToken);
        window.history.replaceState({}, document.title, window.location.pathname);
        return;
      }

      if (magicToken) {
        await this.consumeMagicLink(magicToken, target);
        window.history.replaceState({}, document.title, window.location.pathname);
        return;
      }

      const savedSession = localStorage.getItem(this.config.STORAGE_KEYS.SESSION);
      if (savedSession) {
        try {
          this.setLoading(true, 'Restoring workspace session...');
          const res = await LevmsApi.call('getSessionWorkspace');
          this.applyAuthenticatedWorkspace(res.workspace, res.mailQuotaRemaining);
        } catch (err) {
          localStorage.removeItem(this.config.STORAGE_KEYS.SESSION);
          this.workspace = null;
        } finally {
          this.setLoading(false);
        }
      }

      if (directBookRef) {
        this.activeTopView = 'PUBLIC';
        await this.openPublicBook(directBookRef);
        return;
      }

      if (this.workspace && this.workspace.availableWorkspaces.length > 0) {
        const savedTab = localStorage.getItem(this.config.STORAGE_KEYS.ACTIVE_WORKSPACE);
        if (savedTab && this.workspace.availableWorkspaces.includes(savedTab)) {
          await this.switchWorkspace(savedTab);
        } else {
          await this.switchWorkspace(this.workspace.availableWorkspaces[0]);
        }
      } else {
        await this.loadPublicHub();
      }
    },

    // ========================================================================
    // SHARED UI HELPERS
    // ========================================================================
    setLoading(flag, msg = 'Processing...') {
      this.loading = flag;
      this.loadingMessage = msg;
    },

    showInfo(text) {
      this.banner = { type: 'info', text: text };
    },

    showError(err) {
      const msg = (err && err.message) ? err.message : String(err);
      this.banner = { type: 'error', text: msg };
    },

    clearBanner() {
      this.banner = { type: '', text: '' };
    },

    get currentEditorBook() {
      return this.editorBooks.find(b => b.bookId === this.activeBookId) || null;
    },

    get shareableBookUrl() {
      const b = this.currentEditorBook;
      if (!b) return '';
      return window.location.origin + window.location.pathname + '?book=' + encodeURIComponent(b.bookCode);
    },

    get filteredBookAbstracts() {
      if (this.abstractStatusFilter === 'ALL') return this.bookAbstracts;
      return this.bookAbstracts.filter(a => a.status === this.abstractStatusFilter);
    },

    get filteredAuditLogs() {
      const q = this.auditSearch.trim().toLowerCase();
      if (!q) return this.auditLogs;
      return this.auditLogs.filter(l =>
        l.eventType.toLowerCase().includes(q) ||
        l.targetId.toLowerCase().includes(q) ||
        l.actorEmail.toLowerCase().includes(q) ||
        l.summary.toLowerCase().includes(q)
      );
    },

    get currentAuthorSubmission() {
      return this.mySubmissions.find(s => s.submissionId === this.activeAuthorSubId) || null;
    },

    get currentReviewAssignment() {
      return this.myReviews.find(r => r.reviewId === this.activeReviewId) || null;
    },

    /**
     * Returns ordered `[fieldId, label, value]` entries for an abstract according to `abstractSchema` order,
     * hiding completely empty unmapped fields so imported cards look crisp and well-structured.
     */
    orderedAbstractEntries(abs) {
      if (!abs || !abs.customFields) return [];
      const book = this.currentEditorBook;
      const schema = (book && Array.isArray(book.abstractSchema)) ? book.abstractSchema : [];
      const result = [];
      const visited = new Set();

      schema.forEach(f => {
        if (!f || f.type === 'section_header') return;
        if (Object.prototype.hasOwnProperty.call(abs.customFields, f.id)) {
          const val = String(abs.customFields[f.id] || '').trim();
          if (val !== '' || !f.archived) {
            result.push({ id: f.id, label: f.label, value: val });
          }
          visited.add(f.id);
        }
      });

      Object.keys(abs.customFields).forEach(fid => {
        if (visited.has(fid)) return;
        const val = String(abs.customFields[fid] || '').trim();
        if (val !== '') {
          result.push({ id: fid, label: fid, value: val });
        }
      });

      return result.filter(item => item.value !== '');
    },

    defaultDatePlusDays(days) {
      const d = new Date(Date.now() + days * 24 * 60 * 60 * 1000);
      return d.toISOString().slice(0, 10);
    },

    copyText(txt) {
      navigator.clipboard.writeText(txt);
      this.showInfo('Copied to clipboard: ' + txt);
    },

    resolveFieldLabel(book, fieldId, schemaKey = 'abstractSchema') {
      if (!book || !Array.isArray(book[schemaKey])) return fieldId;
      const found = book[schemaKey].find(f => f.id === fieldId);
      return found ? found.label : fieldId;
    },

    formatAbsRecLabel(rec) {
      switch (rec) {
        case 'RECOMMEND_INVITE': return 'RECOMMEND INVITE';
        case 'RECOMMEND_INVITE_REVISE': return 'INVITE W/ REVISIONS';
        case 'RECOMMEND_REJECT': return 'RECOMMEND REJECT';
        default: return rec || 'NOTE';
      }
    },

    // ========================================================================
    // PUBLIC HUB & DYNAMIC ABSTRACT SUBMISSION
    // ========================================================================
    async loadPublicHub() {
      this.activeTopView = 'PUBLIC';
      this.selectedPublicBook = null;
      try {
        this.setLoading(true, 'Loading active volumes...');
        const res = await LevmsApi.call('listPublicBooks', { sessionToken: '' });
        this.publicBooks = res.books || [];
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async openPublicBook(bookRef) {
      this.clearBanner();
      try {
        this.setLoading(true, 'Loading volume call & abstract form...');
        const res = await LevmsApi.call('getPublicBookDetail', { bookRef: bookRef, sessionToken: '' });
        this.selectedPublicBook = res.book;
        this.resetPublicAbstractForm(res.book);
        this.activeTopView = 'PUBLIC';
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    resetPublicAbstractForm(book) {
      const customInit = {};
      if (book && Array.isArray(book.abstractSchema)) {
        book.abstractSchema.forEach(f => {
          if (f.type === 'checkboxes') customInit[f.id] = [];
          else if (f.type !== 'section_header') customInit[f.id] = '';
        });
      }
      this.publicAbsForm = {
        renderedAt: Date.now(),
        websiteUrl: '',
        corrAuthorName: '',
        corrAuthorEmail: '',
        chapterTitle: '',
        customFields: customInit,
        privacyAccepted: false,
        submittedSuccessId: ''
      };
    },

    togglePublicCheckbox(fieldId, optValue) {
      if (!Array.isArray(this.publicAbsForm.customFields[fieldId])) {
        this.publicAbsForm.customFields[fieldId] = [];
      }
      const arr = this.publicAbsForm.customFields[fieldId];
      const idx = arr.indexOf(optValue);
      if (idx === -1) arr.push(optValue);
      else arr.splice(idx, 1);
    },

    async submitPublicAbstractForm() {
      this.clearBanner();
      if (!this.selectedPublicBook) return;
      const elapsedMs = Date.now() - (this.publicAbsForm.renderedAt || 0);
      try {
        this.setLoading(true, 'Submitting abstract...');
        const res = await LevmsApi.call('submitPublicAbstract', {
          sessionToken: '',
          bookId: this.selectedPublicBook.bookId,
          websiteUrl: this.publicAbsForm.websiteUrl,
          elapsedMs: elapsedMs,
          corrAuthorName: this.publicAbsForm.corrAuthorName,
          corrAuthorEmail: this.publicAbsForm.corrAuthorEmail,
          chapterTitle: this.publicAbsForm.chapterTitle,
          customFields: this.publicAbsForm.customFields,
          privacyAccepted: this.publicAbsForm.privacyAccepted
        });
        this.publicAbsForm.submittedSuccessId = res.abstractId;
        this.showInfo(res.message);
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async downloadTemplateFile(bookId, fileEntry) {
      try {
        this.setLoading(true, 'Downloading ' + fileEntry.filename + '...');
        const res = await LevmsApi.call('downloadPublicTemplate', {
          bookId: bookId,
          fileEntryId: fileEntry.id
        });
        LevmsApi.triggerBase64Download(res.base64, res.filename, res.mimeType);
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    // ========================================================================
    // AUTHENTICATION: PASSWORD LOGIN, OTP RECOVERY & ACCOUNT / URL SETTINGS
    // ========================================================================
    applyAuthenticatedWorkspace(ws, quota) {
      this.workspace = ws;
      if (quota !== undefined && quota !== null) {
        this.mailQuotaRemaining = quota;
      }
    },

    async refreshWorkspaceSummary() {
      try {
        const res = await LevmsApi.call('getSessionWorkspace');
        this.applyAuthenticatedWorkspace(res.workspace, res.mailQuotaRemaining);
      } catch (ignore) {}
    },

    async signInWithPassword() {
      this.clearBanner();
      const email = this.authForm.email.trim();
      const password = this.authForm.password;
      if (!email || !password) {
        return this.showError('Please enter both your email address and password.');
      }
      try {
        this.setLoading(true, 'Signing in with password...');
        const res = await LevmsApi.call('loginWithPassword', {
          email: email,
          password: password,
          sessionToken: ''
        });
        localStorage.setItem(this.config.STORAGE_KEYS.SESSION, res.sessionToken);
        this.authForm.password = '';
        this.applyAuthenticatedWorkspace(res.workspace, res.mailQuotaRemaining);
        if (this.workspace.availableWorkspaces.length > 0) {
          await this.switchWorkspace(this.workspace.availableWorkspaces[0]);
        } else {
          this.activeTopView = 'PUBLIC';
        }
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async requestLoginOtp() {
      this.clearBanner();
      const email = this.authForm.email.trim();
      if (!email || !email.includes('@')) {
        return this.showError('Please enter a valid email address.');
      }
      try {
        this.setLoading(true, 'Requesting 6-digit login code...');
        const res = await LevmsApi.call('requestOtp', { email: email, sessionToken: '' });
        this.authForm.otpStep = true;
        this.showInfo(res.message);
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async verifyLoginOtp() {
      this.clearBanner();
      try {
        this.setLoading(true, 'Verifying 6-digit code...');
        const res = await LevmsApi.call('verifyOtp', {
          email: this.authForm.email.trim(),
          otp: this.authForm.otp.trim(),
          sessionToken: ''
        });
        localStorage.setItem(this.config.STORAGE_KEYS.SESSION, res.sessionToken);
        this.authForm.otp = '';
        this.authForm.otpStep = false;
        this.applyAuthenticatedWorkspace(res.workspace, null);
        if (this.workspace.availableWorkspaces.length > 0) {
          await this.switchWorkspace(this.workspace.availableWorkspaces[0]);
        } else {
          this.activeTopView = 'PUBLIC';
          this.showInfo('Signed in, though no active assignments were found.');
        }
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async openAccountSettingsModal() {
      this.clearBanner();
      this.accountModal = {
        open: true,
        newPassword: '',
        confirmPassword: '',
        frontendUrl: window.location.origin + window.location.pathname
      };
      if (this.workspace && this.workspace.isGlobalAdmin) {
        try {
          const res = await LevmsApi.call('getSystemSettings');
          if (res.frontendUrl) this.accountModal.frontendUrl = res.frontendUrl;
        } catch (ignore) {}
      }
    },

    async saveUserPassword() {
      if (this.accountModal.newPassword.length < 8) {
        return this.showError('Password must be at least 8 characters long.');
      }
      if (this.accountModal.newPassword !== this.accountModal.confirmPassword) {
        return this.showError('New password and confirmation do not match.');
      }
      try {
        this.setLoading(true, 'Saving password...');
        const res = await LevmsApi.call('setPassword', {
          newPassword: this.accountModal.newPassword
        });
        this.accountModal.newPassword = '';
        this.accountModal.confirmPassword = '';
        if (this.workspace) this.workspace.hasPassword = true;
        this.showInfo(res.message);
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async savePortalBaseUrl() {
      try {
        this.setLoading(true, 'Updating Portal Base URL for outgoing action links...');
        const res = await LevmsApi.call('saveSystemSettings', {
          frontendUrl: this.accountModal.frontendUrl
        });
        this.accountModal.frontendUrl = res.frontendUrl;
        this.showInfo('Outgoing email Action Link base URL updated to: ' + res.frontendUrl);
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async consumeOneClickReviewAccept(rawToken) {
      try {
        this.setLoading(true, 'Accepting peer-review invitation & opening workspace...');
        const res = await LevmsApi.call('respondReviewerInvite', {
          token: rawToken,
          decision: 'ACCEPT',
          sessionToken: ''
        });
        localStorage.setItem(this.config.STORAGE_KEYS.SESSION, res.sessionToken);
        this.applyAuthenticatedWorkspace(res.workspace, null);
        this.activeReviewId = res.reviewId || '';
        await this.switchWorkspace('REVIEWER');
        this.showInfo('Thank you for accepting this peer review. You can download the anonymized manuscript below.');
      } catch (err) {
        this.activeTopView = 'LOGIN';
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async submitOneClickDecline() {
      this.clearBanner();
      try {
        this.setLoading(true, 'Recording decline & revoking invitation token...');
        await LevmsApi.call('respondReviewerInvite', {
          token: this.declinePrompt.rawToken,
          decision: 'DECLINE',
          altSuggestions: this.declinePrompt.altSuggestions,
          sessionToken: ''
        });
        this.declinePrompt.completed = true;
        this.showInfo('Your response has been recorded and your invitation token has been removed.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async consumeMagicLink(rawToken, target) {
      try {
        this.setLoading(true, 'Verifying invitation link...');
        const res = await LevmsApi.call('verifyMagicLink', {
          token: rawToken,
          target: target,
          sessionToken: ''
        });
        localStorage.setItem(this.config.STORAGE_KEYS.SESSION, res.sessionToken);
        this.applyAuthenticatedWorkspace(res.workspace, null);
        if (res.matchedContext && res.matchedContext.role === 'AUTHOR') {
          this.activeAuthorSubId = res.matchedContext.submissionId || '';
          await this.switchWorkspace('AUTHOR');
        } else if (res.matchedContext && res.matchedContext.role === 'REVIEWER') {
          this.activeReviewId = res.matchedContext.reviewId || '';
          await this.switchWorkspace('REVIEWER');
        } else if (this.workspace.availableWorkspaces.length > 0) {
          await this.switchWorkspace(this.workspace.availableWorkspaces[0]);
        }
      } catch (err) {
        this.activeTopView = 'LOGIN';
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async switchWorkspace(roleTab) {
      this.clearBanner();
      this.activeTopView = roleTab;
      localStorage.setItem(this.config.STORAGE_KEYS.ACTIVE_WORKSPACE, roleTab);
      if (roleTab === 'EDITOR') {
        await this.loadEditorBooks();
      } else if (roleTab === 'AUTHOR') {
        await this.loadAuthorPortal();
      } else if (roleTab === 'REVIEWER') {
        await this.loadReviewerPortal();
      }
    },

    async signOut() {
      try {
        this.setLoading(true, 'Signing out...');
        await LevmsApi.call('logout');
      } catch (ignore) {
      } finally {
        localStorage.removeItem(this.config.STORAGE_KEYS.SESSION);
        localStorage.removeItem(this.config.STORAGE_KEYS.ACTIVE_WORKSPACE);
        this.workspace = null;
        this.editorBooks = [];
        this.mySubmissions = [];
        this.myReviews = [];
        this.setLoading(false);
        await this.loadPublicHub();
      }
    },

    // ========================================================================
    // EDITOR WORKSPACE: SETTINGS, CO-EDITORS, FORM BUILDERS & TEMPLATES
    // ========================================================================
    async loadEditorBooks() {
      try {
        this.setLoading(true, 'Loading editorial volumes...');
        const res = await LevmsApi.call('listEditorBooks');
        this.editorBooks = res.books || [];
        this.mailQuotaRemaining = res.mailQuotaRemaining;
        const savedBookId = localStorage.getItem(this.config.STORAGE_KEYS.ACTIVE_BOOK_ID);
        if (savedBookId && this.editorBooks.some(b => b.bookId === savedBookId)) {
          await this.selectEditorBook(savedBookId);
        } else if (this.editorBooks.length > 0) {
          await this.selectEditorBook(this.editorBooks[0].bookId);
        } else if (this.workspace && this.workspace.isGlobalAdmin) {
          this.startCreateBook();
        }
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async selectEditorBook(bookId) {
      this.isCreatingBook = false;
      this.activeBookId = bookId;
      localStorage.setItem(this.config.STORAGE_KEYS.ACTIVE_BOOK_ID, bookId);
      const book = this.currentEditorBook;
      if (!book) return;
      this.bookForm = {
        bookId: book.bookId,
        bookCode: book.bookCode,
        bookCodeLocked: book.bookCodeLocked,
        title: book.title,
        visibility: book.visibility,
        senderName: book.senderName,
        privacyNotice: book.privacyNotice,
        subtitleDescription: book.subtitleDescription
      };
      await this.openEditorSubTab(this.editorSubTab);
    },

    startCreateBook() {
      this.isCreatingBook = true;
      this.activeBookId = '';
      this.editorSubTab = 'SETTINGS';
      this.bookForm = {
        bookId: '',
        bookCode: '',
        bookCodeLocked: false,
        title: '',
        visibility: 'UNLISTED',
        senderName: '',
        privacyNotice: 'Personal data submitted in this form is used solely for editorial evaluation of this volume.',
        subtitleDescription: ''
      };
    },

    async saveBookSettings() {
      this.clearBanner();
      try {
        this.setLoading(true, 'Saving volume settings...');
        const res = await LevmsApi.call('saveBook', this.bookForm);
        this.isCreatingBook = false;
        localStorage.setItem(this.config.STORAGE_KEYS.ACTIVE_BOOK_ID, res.bookId);
        await this.loadEditorBooks();
        this.showInfo('Volume settings saved.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async openEditorSubTab(tab) {
      this.editorSubTab = tab;
      this.clearBanner();
      const book = this.currentEditorBook;
      if (!book) return;
      if (tab === 'COEDITORS') {
        await this.loadCoEditors();
      } else if (tab === 'ABS_BUILDER') {
        this.builderFields = JSON.parse(JSON.stringify(book.abstractSchema || []));
        this.builderDirty = false;
      } else if (tab === 'REV_BUILDER') {
        this.builderFields = JSON.parse(JSON.stringify(book.reviewSchema || []));
        this.builderDirty = false;
      } else if (tab === 'TEMPLATES') {
        this.emailTemplatesScope = 'BOOK';
        await this.loadEmailTemplates();
      } else if (tab === 'WORKFLOW') {
        await this.loadEditorWorkflowData();
      } else if (tab === 'AUDIT') {
        await this.loadBookAuditLog();
      }
    },

    async uploadTemplateAsset(fileInputEl) {
      if (!this.tplUpload.file || !this.tplUpload.label.trim()) {
        return this.showError('Provide both a descriptive label and a file.');
      }
      try {
        this.setLoading(true, 'Uploading template file to private Drive folder...');
        const base64 = await LevmsApi.fileToBase64(this.tplUpload.file);
        const res = await LevmsApi.call('uploadPublicTemplate', {
          bookId: this.activeBookId,
          label: this.tplUpload.label.trim(),
          filename: this.tplUpload.file.name,
          mimeType: this.tplUpload.file.type || 'application/octet-stream',
          base64: base64
        });
        this.currentEditorBook.publicFiles = res.publicFiles;
        this.tplUpload = { label: '', file: null };
        if (fileInputEl) fileInputEl.value = '';
        this.showInfo('Public downloadable file uploaded.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async removeTemplateAsset(fileEntryId) {
      if (!confirm('Remove this downloadable file from the book space?')) return;
      try {
        this.setLoading(true, 'Removing file...');
        const res = await LevmsApi.call('deletePublicTemplate', {
          bookId: this.activeBookId,
          fileEntryId: fileEntryId
        });
        this.currentEditorBook.publicFiles = res.publicFiles;
        this.showInfo('File removed.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async loadCoEditors() {
      try {
        this.setLoading(true, 'Loading book editors...');
        const res = await LevmsApi.call('listBookCoEditors', { bookId: this.activeBookId });
        this.bookCoEditors = res.editors || [];
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async assignCoEditor() {
      this.clearBanner();
      try {
        this.setLoading(true, 'Assigning Co-Editor...');
        const res = await LevmsApi.call('assignBookCoEditor', {
          bookId: this.activeBookId,
          email: this.coEditorForm.email,
          fullName: this.coEditorForm.fullName,
          affiliation: this.coEditorForm.affiliation
        });
        this.bookCoEditors = res.editors || [];
        this.coEditorForm = { email: '', fullName: '', affiliation: '' };
        this.showInfo('Co-Editor assigned to this volume.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async removeCoEditor(email) {
      if (!confirm('Remove ' + email + ' as Co-Editor on this volume?')) return;
      try {
        this.setLoading(true, 'Removing Co-Editor...');
        const res = await LevmsApi.call('removeBookCoEditor', {
          bookId: this.activeBookId,
          email: email
        });
        this.bookCoEditors = res.editors || [];
        this.showInfo('Co-Editor access removed.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    addBuilderField(type) {
      this.builderFields.push({
        id: LevmsApi.generateImmutableFieldId(),
        type: type,
        label: type === 'section_header' ? 'New Section Heading' : 'New Question',
        helper: '',
        required: type !== 'section_header',
        options: ['dropdown', 'radio', 'checkboxes'].includes(type) ? ['Option 1', 'Option 2'] : [],
        archived: false
      });
      this.builderDirty = true;
    },

    moveBuilderField(idx, delta) {
      const targetIdx = idx + delta;
      if (targetIdx < 0 || targetIdx >= this.builderFields.length) return;
      const temp = this.builderFields[idx];
      this.builderFields.splice(idx, 1);
      this.builderFields.splice(targetIdx, 0, temp);
      this.builderDirty = true;
    },

    archiveOrDeleteBuilderField(idx) {
      const book = this.currentEditorBook;
      const hasExistingData = this.editorSubTab === 'ABS_BUILDER'
        ? (book && book.stats.abstracts > 0)
        : (book && book.stats.manuscripts > 0);
      if (hasExistingData) this.builderFields[idx].archived = !this.builderFields[idx].archived;
      else this.builderFields.splice(idx, 1);
      this.builderDirty = true;
    },

    updateFieldOptionsCsv(field, rawText) {
      field.options = String(rawText || '').split('\n').map(s => s.trim()).filter(Boolean);
      this.builderDirty = true;
    },

    async saveCurrentFormSchema() {
      const schemaType = this.editorSubTab === 'ABS_BUILDER' ? 'ABSTRACT' : 'REVIEW';
      try {
        this.setLoading(true, 'Saving ' + schemaType + ' form schema...');
        const res = await LevmsApi.call('saveFormSchema', {
          bookId: this.activeBookId,
          schemaType: schemaType,
          fields: this.builderFields
        });
        this.builderFields = res.schema;
        if (schemaType === 'ABSTRACT') this.currentEditorBook.abstractSchema = res.schema;
        else this.currentEditorBook.reviewSchema = res.schema;
        this.builderDirty = false;
        this.showInfo(schemaType + ' form schema saved.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async loadEmailTemplates() {
      const targetBookId = this.emailTemplatesScope === 'GLOBAL_DEFAULT' ? 'GLOBAL_DEFAULT' : this.activeBookId;
      try {
        this.setLoading(true, 'Loading email templates...');
        const res = await LevmsApi.call('listEmailTemplates', { bookId: targetBookId });
        this.emailTemplates = res.templates || [];
        this.editingTemplate = this.emailTemplates[0] ? JSON.parse(JSON.stringify(this.emailTemplates[0])) : null;
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    selectTemplateToEdit(tpl) {
      this.editingTemplate = JSON.parse(JSON.stringify(tpl));
    },

    async saveEditedTemplate() {
      if (!this.editingTemplate) return;
      const targetBookId = this.emailTemplatesScope === 'GLOBAL_DEFAULT' ? 'GLOBAL_DEFAULT' : this.activeBookId;
      try {
        this.setLoading(true, 'Saving email template...');
        const res = await LevmsApi.call('saveEmailTemplate', {
          bookId: targetBookId,
          triggerKey: this.editingTemplate.triggerKey,
          subjectTemplate: this.editingTemplate.subjectTemplate,
          bodyTemplate: this.editingTemplate.bodyTemplate
        });
        this.emailTemplates = res.templates || [];
        const refreshed = this.emailTemplates.find(t => t.triggerKey === this.editingTemplate.triggerKey);
        if (refreshed) this.editingTemplate = JSON.parse(JSON.stringify(refreshed));
        this.showInfo('Template ' + this.editingTemplate.triggerKey + ' saved.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    // ========================================================================
    // EDITOR WORKFLOW: SMART EXCEL IMPORTER, ABSTRACT REVIEW & TRIAGE
    // ========================================================================
    async loadEditorWorkflowData() {
      if (!this.activeBookId) return;
      try {
        this.setLoading(true, 'Loading abstracts, manuscripts & peer reviews...');
        const [absRes, msRes, tplRes, coEdRes] = await Promise.all([
          LevmsApi.call('listBookAbstracts', { bookId: this.activeBookId }),
          LevmsApi.call('listBookManuscripts', { bookId: this.activeBookId }),
          LevmsApi.call('listEmailTemplates', { bookId: this.activeBookId }),
          LevmsApi.call('listBookCoEditors', { bookId: this.activeBookId })
        ]);
        this.bookAbstracts = absRes.abstracts || [];
        this.bookManuscripts = msRes.manuscripts || [];
        this.emailTemplates = tplRes.templates || [];
        this.bookCoEditors = coEdRes.editors || [];
        if (this.currentEditorBook) {
          this.currentEditorBook.stats.abstracts = this.bookAbstracts.length;
          this.currentEditorBook.stats.manuscripts = this.bookManuscripts.length;
          this.currentEditorBook.bookCodeLocked = this.bookManuscripts.length > 0;
        }
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    downloadExcelAbstractTemplate() {
      try {
        LevmsExcelImporter.downloadBookAbstractTemplate(this.currentEditorBook);
      } catch (err) {
        this.showError(err);
      }
    },

    async handleExcelFilePicked(event) {
      const file = event.target.files[0];
      event.target.value = '';
      if (!file || !this.currentEditorBook) return;
      try {
        this.setLoading(true, 'Analyzing Excel columns, Author 1..N groups & duplicates...');
        const parsed = await LevmsExcelImporter.parseSpreadsheet(file);
        const analysis = LevmsExcelImporter.analyzeSpreadsheet(
          parsed.headers,
          parsed.rawRows,
          this.currentEditorBook.abstractSchema || []
        );

        this.excelImportModal = {
          open: true,
          filename: file.name,
          headers: parsed.headers,
          rawRows: parsed.rawRows,
          markReceiptPending: false,
          skipDuplicates: true,
          replaceDefaultSchemaIfEmpty: (this.bookAbstracts.length === 0 && analysis.autoCreateFields.length > 0),
          duplicateRowNumbers: analysis.duplicateRowNumbers,
          columnMap: analysis.columnMap,
          authorGrouping: analysis.authorGrouping,
          autoCreateFields: analysis.autoCreateFields
        };
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async executeExcelBatchImport() {
      this.clearBanner();
      try {
        const book = this.currentEditorBook;
        if (!book) return;

        // If book has 0 prior abstracts and user ticked `replaceDefaultSchemaIfEmpty`,
        // start from only the fields actually mapped/auto-created so unused defaults don't clutter the form
        let baseSchema = JSON.parse(JSON.stringify(book.abstractSchema || []));
        if (this.bookAbstracts.length === 0 && this.excelImportModal.replaceDefaultSchemaIfEmpty) {
          baseSchema = baseSchema.filter(f => {
            const isMapped = Boolean(this.excelImportModal.columnMap.custom && this.excelImportModal.columnMap.custom[f.id]);
            const isAuthorTarget = this.excelImportModal.authorGrouping.enabled &&
              (f.id === this.excelImportModal.authorGrouping.contributorsFieldId || f.id === this.excelImportModal.authorGrouping.biosFieldId);
            return isMapped || isAuthorTarget;
          });
        }

        const prepared = LevmsExcelImporter.prepareSmartImport({
          rawRows: this.excelImportModal.rawRows,
          currentSchema: baseSchema,
          columnMap: this.excelImportModal.columnMap,
          authorGrouping: this.excelImportModal.authorGrouping,
          autoCreateFields: this.excelImportModal.autoCreateFields,
          skipDuplicates: this.excelImportModal.skipDuplicates
        });

        if (prepared.batchRows.length === 0) {
          return this.showError('No valid rows remained to import after filtering.');
        }

        // Step 1: Sync updated `Abstract_Schema_JSON` first if new columns / Author groups were added
        if (prepared.schemaChanged || (this.bookAbstracts.length === 0 && this.excelImportModal.replaceDefaultSchemaIfEmpty)) {
          this.setLoading(true, 'Syncing volume Abstract Schema to match Excel columns...');
          const cleanSchema = prepared.updatedSchema.map(f => {
            const copy = Object.assign({}, f);
            delete copy._unmappedInThisImport;
            return copy;
          });
          const schemaRes = await LevmsApi.call('saveFormSchema', {
            bookId: this.activeBookId,
            schemaType: 'ABSTRACT',
            fields: cleanSchema
          });
          book.abstractSchema = schemaRes.schema;
        }

        // Step 2: Batch-import all formatted rows
        this.setLoading(true, 'Importing ' + prepared.batchRows.length + ' formatted abstracts...');
        const res = await LevmsApi.call('importAbstractsBatch', {
          bookId: this.activeBookId,
          rows: prepared.batchRows,
          markReceiptPending: this.excelImportModal.markReceiptPending
        });

        this.bookAbstracts = res.abstracts || [];
        book.stats.abstracts = this.bookAbstracts.length;
        this.excelImportModal.open = false;
        this.showInfo('Successfully synced schema & imported ' + res.importedCount + ' abstracts.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    toggleAbstractReviewPanel(abs) {
      if (this.expandedAbstractId === abs.abstractId) {
        this.expandedAbstractId = '';
        return;
      }
      this.expandedAbstractId = abs.abstractId;
      const myEmail = this.workspace ? this.workspace.email : '';
      const mine = (abs.abstractReviews || []).find(r => r.editorEmail === myEmail);
      this.absReviewDraft = {
        recommendation: mine ? mine.recommendation : 'RECOMMEND_INVITE',
        commentsToAuthor: mine ? mine.commentsToAuthor : '',
        internalNotes: mine ? mine.internalNotes : ''
      };
    },

    async submitCoEditorAbstractReview(abs) {
      try {
        this.setLoading(true, 'Saving abstract review & recommendation...');
        const res = await LevmsApi.call('saveAbstractReview', {
          abstractId: abs.abstractId,
          recommendation: this.absReviewDraft.recommendation,
          commentsToAuthor: this.absReviewDraft.commentsToAuthor,
          internalNotes: this.absReviewDraft.internalNotes
        });
        abs.abstractReviews = res.abstractReviews;
        this.showInfo('Abstract review saved for ' + abs.abstractId + '.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async loadBookAuditLog() {
      if (!this.activeBookId) return;
      try {
        this.setLoading(true, 'Loading volume audit log...');
        const res = await LevmsApi.call('listAuditLog', { bookId: this.activeBookId });
        this.auditLogs = res.logs || [];
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    findBookTemplate(triggerKey) {
      return this.emailTemplates.find(t => t.triggerKey === triggerKey) || { subjectTemplate: '', bodyTemplate: '' };
    },

    openAbstractTriageModal(abs, decision) {
      const isInvite = decision === 'INVITE';
      const tpl = this.findBookTemplate(isInvite ? 'ABS_ACCEPT_INVITE' : 'ABS_REJECT');
      const compiledAuthorComments = (abs.abstractReviews || [])
        .map(r => (r.commentsToAuthor || '').trim())
        .filter(Boolean)
        .join('\n\n');

      let bodyTpl = tpl.bodyTemplate || '';
      if (bodyTpl.indexOf('{{AbstractComments}}') === -1) {
        bodyTpl += '\n\n{{AbstractComments}}';
      }

      this.triageModal = {
        open: true,
        mode: isInvite ? 'ABSTRACT_INVITE' : 'ABSTRACT_REJECT',
        abstractId: abs.abstractId,
        corrAuthorName: abs.corrAuthorName,
        corrAuthorEmail: abs.corrAuthorEmail,
        chapterTitle: abs.chapterTitle,
        manuscriptDueDate: this.defaultDatePlusDays(60),
        decisionCommentsToAuthor: abs.decisionCommentsToAuthor || compiledAuthorComments,
        coEditorSummary: abs.abstractReviews || [],
        cc: '',
        subject: tpl.subjectTemplate,
        body: bodyTpl
      };
    },

    openDirectInviteModal() {
      const tpl = this.findBookTemplate('ABS_ACCEPT_INVITE');
      this.triageModal = {
        open: true,
        mode: 'DIRECT_INVITE',
        abstractId: '',
        corrAuthorName: '',
        corrAuthorEmail: '',
        chapterTitle: '',
        manuscriptDueDate: this.defaultDatePlusDays(60),
        decisionCommentsToAuthor: '',
        coEditorSummary: [],
        cc: '',
        subject: tpl.subjectTemplate,
        body: tpl.bodyTemplate
      };
    },

    async confirmTriageOrDirectInvite() {
      try {
        this.setLoading(true, 'Recording Lead Editor decision & dispatching email...');
        if (this.triageModal.mode === 'DIRECT_INVITE') {
          const res = await LevmsApi.call('createDirectChapterInvite', {
            bookId: this.activeBookId,
            chapterTitle: this.triageModal.chapterTitle,
            corrAuthorName: this.triageModal.corrAuthorName,
            corrAuthorEmail: this.triageModal.corrAuthorEmail,
            manuscriptDueDate: this.triageModal.manuscriptDueDate,
            decisionCommentsToAuthor: this.triageModal.decisionCommentsToAuthor,
            emailPayload: {
              send: true,
              to: this.triageModal.corrAuthorEmail,
              cc: this.triageModal.cc,
              subject: this.triageModal.subject,
              body: this.triageModal.body
            }
          });
          this.mailQuotaRemaining = res.remainingDailyQuota;
          this.triageModal.open = false;
          this.workflowPane = 'MANUSCRIPTS';
          await this.loadEditorWorkflowData();
          await this.refreshWorkspaceSummary();
          this.showInfo('Created chapter ' + res.submissionId + ' and sent author invitation.');
        } else {
          const decision = this.triageModal.mode === 'ABSTRACT_INVITE' ? 'INVITE' : 'REJECT';
          const res = await LevmsApi.call('triageAbstract', {
            abstractId: this.triageModal.abstractId,
            decision: decision,
            manuscriptDueDate: this.triageModal.manuscriptDueDate,
            decisionCommentsToAuthor: this.triageModal.decisionCommentsToAuthor,
            emailPayload: {
              send: true,
              to: this.triageModal.corrAuthorEmail,
              cc: this.triageModal.cc,
              subject: this.triageModal.subject,
              body: this.triageModal.body
            }
          });
          this.mailQuotaRemaining = res.remainingDailyQuota;
          this.triageModal.open = false;
          await this.loadEditorWorkflowData();
          await this.refreshWorkspaceSummary();
          this.showInfo(
            decision === 'INVITE'
              ? ('Accepted abstract as ' + res.submissionId + ' and sent full-chapter invite.')
              : 'Recorded abstract rejection and notified author.'
          );
        }
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    openInviteReviewerModal(ms) {
      const tpl = this.findBookTemplate('REV_INVITE');
      let bodyWithAbstract = tpl.bodyTemplate;
      if (ms.abstractText && !bodyWithAbstract.includes(ms.abstractText)) {
        bodyWithAbstract += '\n\n--- CHAPTER ABSTRACT ---\n' + ms.abstractText;
      }
      this.reviewerInviteModal = {
        open: true,
        submissionId: ms.submissionId,
        chapterTitle: ms.chapterTitle,
        version: ms.currentVersion,
        reviewerName: '',
        reviewerEmail: '',
        reviewerAffiliation: '',
        acceptDueDate: this.defaultDatePlusDays(7),
        reviewDueDate: this.defaultDatePlusDays(28),
        cc: '',
        subject: tpl.subjectTemplate,
        body: bodyWithAbstract
      };
    },

    async confirmInviteReviewer() {
      try {
        this.setLoading(true, 'Creating reviewer invitation & sending one-click links...');
        const res = await LevmsApi.call('inviteReviewer', {
          submissionId: this.reviewerInviteModal.submissionId,
          reviewerName: this.reviewerInviteModal.reviewerName,
          reviewerEmail: this.reviewerInviteModal.reviewerEmail,
          reviewerAffiliation: this.reviewerInviteModal.reviewerAffiliation,
          acceptDueDate: this.reviewerInviteModal.acceptDueDate,
          reviewDueDate: this.reviewerInviteModal.reviewDueDate,
          emailPayload: {
            send: true,
            to: this.reviewerInviteModal.reviewerEmail,
            cc: this.reviewerInviteModal.cc,
            subject: this.reviewerInviteModal.subject,
            body: this.reviewerInviteModal.body
          }
        });
        this.mailQuotaRemaining = res.remainingDailyQuota;
        this.expandedMsId = this.reviewerInviteModal.submissionId;
        this.reviewerInviteModal.open = false;
        await this.loadEditorWorkflowData();
        await this.refreshWorkspaceSummary();
        this.showInfo('Reviewer invitation (' + res.reviewId + ') sent.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    openReviewerExtendOrRemindModal(rev) {
      this.reviewerExtendModal = {
        open: true,
        reviewId: rev.reviewId,
        reviewerName: rev.reviewerName || rev.reviewerEmail,
        reviewerEmail: rev.reviewerEmail,
        status: rev.status,
        acceptDueDate: rev.acceptDueDate || this.defaultDatePlusDays(7),
        reviewDueDate: rev.reviewDueDate || this.defaultDatePlusDays(21)
      };
    },

    async executeReviewerRefreshAndOpenEmail() {
      try {
        this.setLoading(true, 'Refreshing reviewer link & deadlines...');
        const res = await LevmsApi.call('resendOrExtendInvite', {
          reviewId: this.reviewerExtendModal.reviewId,
          acceptDueDate: this.reviewerExtendModal.acceptDueDate,
          reviewDueDate: this.reviewerExtendModal.reviewDueDate
        });
        this.reviewerExtendModal.open = false;
        await this.loadEditorWorkflowData();

        const mc = res.mergeContext;
        const triggerKey = res.status === 'ACCEPTED' ? 'REV_REMINDER' : 'REV_INVITE';
        const tpl = this.findBookTemplate(triggerKey);
        const replaceAllTags = (str) => String(str || '')
          .replace(/\{\{RecipientName\}\}/g, mc.RecipientName)
          .replace(/\{\{BookCode\}\}/g, mc.BookCode)
          .replace(/\{\{BookTitle\}\}/g, mc.BookTitle)
          .replace(/\{\{ChapterTitle\}\}/g, mc.ChapterTitle)
          .replace(/\{\{SubmissionID\}\}/g, mc.SubmissionID)
          .replace(/\{\{AcceptDeadline\}\}/g, mc.AcceptDeadline)
          .replace(/\{\{ReviewDeadline\}\}/g, mc.ReviewDeadline)
          .replace(/\{\{ActionLink\}\}/g, mc.ActionLink)
          .replace(/\{\{AcceptLink\}\}/g, mc.AcceptLink)
          .replace(/\{\{DeclineLink\}\}/g, mc.DeclineLink);

        this.openEmailPreviewModal({
          bookId: this.activeBookId,
          targetId: this.reviewerExtendModal.reviewId,
          to: mc.RecipientEmail,
          cc: '',
          subject: replaceAllTags(tpl.subjectTemplate),
          body: replaceAllTags(tpl.bodyTemplate)
        });
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    buildAnonymizedCommentsBlock(ms) {
      const submitted = (ms.reviews || []).filter(r => r.version === ms.currentVersion && r.status === 'SUBMITTED');
      if (submitted.length === 0) return '';
      return submitted.map((r, i) => {
        const label = 'REVIEWER ' + (i + 1) + ' (' + r.recommendation.replace('_', ' ') + ')';
        return '=== ' + label + ' ===\n' + r.commentsToAuthor;
      }).join('\n\n');
    },

    openEditorialDecisionModal(ms, initialDecision = 'MINOR_REVISION') {
      const submittedWithFiles = (ms.reviews || []).filter(
        r => r.version === ms.currentVersion && r.status === 'SUBMITTED' && r.hasTrackedFile
      );
      this.decisionModal = {
        open: true,
        submissionId: ms.submissionId,
        chapterTitle: ms.chapterTitle,
        version: ms.currentVersion,
        corrAuthorEmail: ms.corrAuthorEmail,
        decision: initialDecision,
        manuscriptDueDate: this.defaultDatePlusDays(30),
        availableTrackedReviews: submittedWithFiles,
        attachReviewIds: submittedWithFiles.map(r => r.reviewId),
        cc: (ms.coAuthors || []).map(ca => ca.email).filter(Boolean).join(', '),
        subject: '',
        body: ''
      };
      this.populateDecisionTemplateForChoice(ms);
    },

    populateDecisionTemplateForChoice(msRef) {
      const ms = msRef || this.bookManuscripts.find(m => m.submissionId === this.decisionModal.submissionId);
      if (!ms) return;
      const d = this.decisionModal.decision;
      const trigger = d === 'ACCEPT'
        ? 'ED_DECISION_ACCEPT'
        : (d === 'REJECT' ? 'ED_DECISION_REJECT' : 'ED_DECISION_RR');
      const tpl = this.findBookTemplate(trigger);
      const commentsBlock = this.buildAnonymizedCommentsBlock(ms);
      this.decisionModal.subject = tpl.subjectTemplate;
      this.decisionModal.body = tpl.bodyTemplate.replace(/\{\{ReviewerCommentsBlock\}\}/g, commentsBlock);
    },

    toggleAttachTrackedReview(reviewId) {
      const idx = this.decisionModal.attachReviewIds.indexOf(reviewId);
      if (idx === -1) this.decisionModal.attachReviewIds.push(reviewId);
      else this.decisionModal.attachReviewIds.splice(idx, 1);
    },

    async confirmEditorialDecision() {
      try {
        this.setLoading(true, 'Recording editorial decision & sending personalized email...');
        const res = await LevmsApi.call('recordEditorialDecision', {
          submissionId: this.decisionModal.submissionId,
          decision: this.decisionModal.decision,
          manuscriptDueDate: this.decisionModal.manuscriptDueDate,
          attachReviewIds: this.decisionModal.attachReviewIds,
          emailPayload: {
            send: true,
            to: this.decisionModal.corrAuthorEmail,
            cc: this.decisionModal.cc,
            subject: this.decisionModal.subject,
            body: this.decisionModal.body
          }
        });
        this.mailQuotaRemaining = res.remainingDailyQuota;
        this.decisionModal.open = false;
        await this.loadEditorWorkflowData();
        this.showInfo('Decision recorded (' + res.newStatus + ') for ' + res.submissionId + '.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async editorWithdrawAbstract(abs) {
      if (!confirm('Mark abstract ' + abs.abstractId + ' as WITHDRAWN?')) return;
      try {
        this.setLoading(true, 'Marking abstract withdrawn...');
        await LevmsApi.call('withdrawSubmission', { abstractId: abs.abstractId });
        await this.loadEditorWorkflowData();
        this.showInfo('Abstract ' + abs.abstractId + ' marked WITHDRAWN.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async editorWithdrawManuscript(ms) {
      if (!confirm('Mark chapter ' + ms.submissionId + ' as WITHDRAWN and revoke any active reviewer links?')) return;
      try {
        this.setLoading(true, 'Withdrawing chapter...');
        await LevmsApi.call('withdrawSubmission', { submissionId: ms.submissionId });
        await this.loadEditorWorkflowData();
        this.showInfo('Chapter ' + ms.submissionId + ' marked WITHDRAWN.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    openExtendOrResendModal(ms) {
      this.extendModal = {
        open: true,
        submissionId: ms.submissionId,
        manuscriptDueDate: ms.manuscriptDueDate || this.defaultDatePlusDays(30)
      };
    },

    async executeExtendAndOpenEmail() {
      try {
        this.setLoading(true, 'Generating fresh magic link & updating due date...');
        const res = await LevmsApi.call('resendOrExtendInvite', {
          submissionId: this.extendModal.submissionId,
          manuscriptDueDate: this.extendModal.manuscriptDueDate
        });
        this.extendModal.open = false;
        await this.loadEditorWorkflowData();
        const mc = res.mergeContext;
        const tpl = this.findBookTemplate('ABS_ACCEPT_INVITE');
        const subj = tpl.subjectTemplate
          .replace(/\{\{BookCode\}\}/g, mc.BookCode)
          .replace(/\{\{SubmissionID\}\}/g, mc.SubmissionID)
          .replace(/\{\{ChapterTitle\}\}/g, mc.ChapterTitle);
        const body = tpl.bodyTemplate
          .replace(/\{\{RecipientName\}\}/g, mc.RecipientName)
          .replace(/\{\{BookCode\}\}/g, mc.BookCode)
          .replace(/\{\{BookTitle\}\}/g, mc.BookTitle)
          .replace(/\{\{ChapterTitle\}\}/g, mc.ChapterTitle)
          .replace(/\{\{SubmissionID\}\}/g, mc.SubmissionID)
          .replace(/\{\{ManuscriptDeadline\}\}/g, mc.ManuscriptDeadline)
          .replace(/\{\{AbstractComments\}\}/g, '')
          .replace(/\{\{ActionLink\}\}/g, mc.ActionLink);

        this.openEmailPreviewModal({
          bookId: this.activeBookId,
          targetId: mc.SubmissionID,
          to: mc.RecipientEmail,
          cc: '',
          subject: subj,
          body: body
        });
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    openCoiAssignModal(ms) {
      this.coiAssignModal = {
        open: true,
        submissionId: ms.submissionId,
        handlingEditorEmail: ms.handlingEditorEmail || ''
      };
    },

    async saveHandlingEditorOverride() {
      try {
        this.setLoading(true, 'Saving COI Handling Editor...');
        await LevmsApi.call('setHandlingEditor', {
          submissionId: this.coiAssignModal.submissionId,
          handlingEditorEmail: this.coiAssignModal.handlingEditorEmail
        });
        this.coiAssignModal.open = false;
        await this.loadEditorWorkflowData();
        this.showInfo('Handling Editor updated for ' + this.coiAssignModal.submissionId + '.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async downloadProtectedDocx(submissionId, versionKey, fileKind, reviewId = '') {
      try {
        this.setLoading(true, 'Downloading private .docx file via API...');
        const res = await LevmsApi.call('downloadProtectedFile', {
          submissionId: submissionId,
          versionKey: versionKey,
          fileKind: fileKind,
          reviewId: reviewId
        });
        LevmsApi.triggerBase64Download(res.base64, res.filename, res.mimeType);
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    // ========================================================================
    // AUTHOR PORTAL (`v1` & `v2+` R&R)
    // ========================================================================
    async loadAuthorPortal() {
      try {
        this.setLoading(true, 'Loading your invited chapter submissions...');
        const res = await LevmsApi.call('listMySubmissions');
        this.mySubmissions = res.submissions || [];
        if (this.mySubmissions.length > 0) {
          const exists = this.mySubmissions.some(s => s.submissionId === this.activeAuthorSubId);
          const pickId = exists ? this.activeAuthorSubId : this.mySubmissions[0].submissionId;
          this.selectAuthorSubmission(pickId);
        } else {
          this.activeAuthorSubId = '';
        }
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    selectAuthorSubmission(submissionId) {
      this.activeAuthorSubId = submissionId;
      const sub = this.currentAuthorSubmission;
      if (!sub) return;
      const defaultDec = {
        coi: { choice: 'NO', details: '' },
        funding: { choice: 'NO', details: '' },
        aiUse: { choice: 'NO', details: '' },
        ethics: { choice: 'NO', details: '' },
        copyright: { choice: 'NO', details: '' }
      };
      this.authorUploadForm = {
        chapterTitle: sub.chapterTitle || '',
        abstractText: sub.abstractText || '',
        keywords: sub.keywords || '',
        coAuthors: Array.isArray(sub.coAuthors) ? JSON.parse(JSON.stringify(sub.coAuthors)) : [],
        declarations: Object.assign(defaultDec, JSON.parse(JSON.stringify(sub.declarations || {}))),
        anonymityConfirmed: false,
        trackedChangesWarning: false,
        trackedChangesAcceptedOverride: false,
        scrubbedFiles: { blind: null, titlePage: null, response: null, checklist: null }
      };
    },

    addCoAuthorRow() {
      this.authorUploadForm.coAuthors.push({ name: '', affiliation: '', email: '', orcid: '' });
    },

    removeCoAuthorRow(idx) {
      this.authorUploadForm.coAuthors.splice(idx, 1);
    },

    async handleAuthorDocxSelected(slot, event) {
      const file = event.target.files[0];
      if (!file) {
        this.authorUploadForm.scrubbedFiles[slot] = null;
        return;
      }
      if (!/\.docx$/i.test(file.name)) {
        event.target.value = '';
        return this.showError('Only Microsoft Word (.docx) files are accepted.');
      }
      try {
        if (slot === 'titlePage') {
          this.setLoading(true, 'Preparing Title Page (.docx)...');
          const base64 = await LevmsApi.fileToBase64(file);
          this.authorUploadForm.scrubbedFiles.titlePage = { filename: file.name, base64: base64 };
        } else {
          this.setLoading(true, 'Scrubbing hidden OOXML author properties in browser...');
          const scrubbed = await LevmsDocxScrubber.scrubFileToBase64(file, 'Author');
          this.authorUploadForm.scrubbedFiles[slot] = {
            filename: file.name,
            base64: scrubbed.base64,
            hadTrackedOrComments: scrubbed.hadTrackedOrComments
          };
          if (slot === 'blind') {
            this.authorUploadForm.trackedChangesWarning = scrubbed.hadTrackedOrComments;
            this.authorUploadForm.trackedChangesAcceptedOverride = false;
          }
        }
      } catch (err) {
        event.target.value = '';
        this.authorUploadForm.scrubbedFiles[slot] = null;
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async submitAuthorChapterUpload() {
      this.clearBanner();
      const sub = this.currentAuthorSubmission;
      if (!sub) return;
      if (this.authorUploadForm.trackedChangesWarning && !this.authorUploadForm.trackedChangesAcceptedOverride) {
        return this.showError('Your Blind Manuscript contains Tracked Changes or Word Comments. Either upload a clean version or tick the confirmation box to proceed with anonymized ("Author") edits.');
      }
      try {
        this.setLoading(true, 'Verifying scrubbed .docx & uploading to private volume archive...');
        const res = await LevmsApi.call('submitAuthorManuscript', {
          submissionId: sub.submissionId,
          chapterTitle: this.authorUploadForm.chapterTitle,
          abstractText: this.authorUploadForm.abstractText,
          keywords: this.authorUploadForm.keywords,
          coAuthors: this.authorUploadForm.coAuthors,
          declarations: this.authorUploadForm.declarations,
          anonymityConfirmed: this.authorUploadForm.anonymityConfirmed,
          files: this.authorUploadForm.scrubbedFiles
        });
        await this.loadAuthorPortal();
        this.showInfo('Manuscript ' + res.submissionId + ' (v' + res.version + ') uploaded and verified.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async authorWithdrawChapter() {
      const sub = this.currentAuthorSubmission;
      if (!sub) return;
      if (!confirm('Withdraw chapter ' + sub.submissionId + '? This closes your submission link.')) return;
      try {
        this.setLoading(true, 'Withdrawing chapter submission...');
        await LevmsApi.call('withdrawSubmission', { submissionId: sub.submissionId });
        await this.loadAuthorPortal();
        await this.refreshWorkspaceSummary();
        this.showInfo('Chapter ' + sub.submissionId + ' has been withdrawn.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    // ========================================================================
    // DOUBLE-BLIND REVIEWER PORTAL
    // ========================================================================
    async loadReviewerPortal() {
      try {
        this.setLoading(true, 'Loading your peer-review assignments...');
        const res = await LevmsApi.call('listMyReviews');
        this.myReviews = res.reviews || [];
        if (this.myReviews.length > 0) {
          const exists = this.myReviews.some(r => r.reviewId === this.activeReviewId);
          const pickId = exists ? this.activeReviewId : this.myReviews[0].reviewId;
          this.selectReviewAssignment(pickId);
        } else {
          this.activeReviewId = '';
        }
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    selectReviewAssignment(reviewId) {
      this.activeReviewId = reviewId;
      this.portalDeclineNotes = '';
      const rev = this.currentReviewAssignment;
      if (!rev) return;
      const customInit = {};
      (rev.reviewSchema || []).forEach(f => {
        if (f.type === 'checkboxes') customInit[f.id] = [];
        else if (f.type !== 'section_header') {
          customInit[f.id] = (rev.savedResponses.customCriteria && rev.savedResponses.customCriteria[f.id]) || '';
        }
      });
      this.reviewForm = {
        customCriteria: customInit,
        recommendation: rev.savedResponses.recommendation || '',
        commentsToAuthor: rev.savedResponses.commentsToAuthor || '',
        commentsToEditor: rev.savedResponses.commentsToEditor || '',
        trackedFile: null
      };
    },

    toggleReviewerCheckbox(fieldId, optValue) {
      if (!Array.isArray(this.reviewForm.customCriteria[fieldId])) {
        this.reviewForm.customCriteria[fieldId] = [];
      }
      const arr = this.reviewForm.customCriteria[fieldId];
      const idx = arr.indexOf(optValue);
      if (idx === -1) arr.push(optValue);
      else arr.splice(idx, 1);
    },

    async respondFromReviewerPortal(decision) {
      const rev = this.currentReviewAssignment;
      if (!rev) return;
      try {
        this.setLoading(true, decision === 'ACCEPT' ? 'Accepting review...' : 'Declining review...');
        await LevmsApi.call('respondReviewerInvite', {
          reviewId: rev.reviewId,
          decision: decision,
          altSuggestions: this.portalDeclineNotes
        });
        await this.refreshWorkspaceSummary();
        await this.loadReviewerPortal();
        this.showInfo(decision === 'ACCEPT' ? 'Invitation accepted. You may now download the manuscript.' : 'Invitation declined.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async handleReviewerTrackedDocxSelected(event) {
      const file = event.target.files[0];
      if (!file) {
        this.reviewForm.trackedFile = null;
        return;
      }
      if (!/\.docx$/i.test(file.name)) {
        event.target.value = '';
        return this.showError('Only Microsoft Word (.docx) files are accepted.');
      }
      try {
        this.setLoading(true, 'Scrubbing your name from Word Tracked Changes, people.xml & properties...');
        const scrubbed = await LevmsDocxScrubber.scrubFileToBase64(file, 'Reviewer');
        this.reviewForm.trackedFile = {
          filename: file.name,
          base64: scrubbed.base64
        };
      } catch (err) {
        event.target.value = '';
        this.reviewForm.trackedFile = null;
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    async submitCompletedPeerReview() {
      this.clearBanner();
      const rev = this.currentReviewAssignment;
      if (!rev) return;
      if (!confirm('Submit your completed peer review for ' + rev.submissionId + '? Once submitted, the evaluation is locked.')) return;
      try {
        this.setLoading(true, 'Verifying anonymized review & saving...');
        await LevmsApi.call('submitPeerReview', {
          reviewId: rev.reviewId,
          customCriteria: this.reviewForm.customCriteria,
          recommendation: this.reviewForm.recommendation,
          commentsToAuthor: this.reviewForm.commentsToAuthor,
          commentsToEditor: this.reviewForm.commentsToEditor,
          trackedFile: this.reviewForm.trackedFile
        });
        await this.loadReviewerPortal();
        this.showInfo('Thank you! Your peer review for ' + rev.submissionId + ' has been recorded.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    // ========================================================================
    // GENERIC PREVIEW & SEND EMAIL MODAL
    // ========================================================================
    openEmailPreviewModal({ bookId, targetId = '', to = '', cc = '', subject = '', body = '', onSent = null }) {
      this.emailModal = {
        open: true,
        bookId: bookId || this.activeBookId,
        targetId: targetId,
        to: to,
        cc: cc,
        subject: subject,
        body: body,
        onSentCallback: onSent
      };
    },

    openTestPreviewFromTemplate() {
      if (!this.editingTemplate) return;
      const b = this.currentEditorBook;
      const sampleSubject = this.editingTemplate.subjectTemplate
        .replace(/\{\{BookCode\}\}/g, b ? b.bookCode : 'BOOK27')
        .replace(/\{\{SubmissionID\}\}/g, b ? (b.bookCode + '-Ch01') : 'BOOK27-Ch01')
        .replace(/\{\{ChapterTitle\}\}/g, 'Sample Chapter Title');
      const sampleBody = this.editingTemplate.bodyTemplate
        .replace(/\{\{RecipientName\}\}/g, this.workspace.fullName || 'Colleague')
        .replace(/\{\{BookCode\}\}/g, b ? b.bookCode : 'BOOK27')
        .replace(/\{\{BookTitle\}\}/g, b ? b.title : 'Sample Volume')
        .replace(/\{\{ChapterTitle\}\}/g, 'Sample Chapter Title')
        .replace(/\{\{SubmissionID\}\}/g, b ? (b.bookCode + '-Ch01') : 'BOOK27-Ch01')
        .replace(/\{\{AbstractComments\}\}/g, '--- EDITORIAL COMMENTS ON ABSTRACT ---\nSample abstract review comments here.')
        .replace(/\{\{ActionLink\}\}/g, window.location.origin + window.location.pathname);

      this.openEmailPreviewModal({
        bookId: this.activeBookId,
        targetId: 'TEMPLATE_TEST',
        to: this.workspace.email,
        cc: '',
        subject: sampleSubject,
        body: sampleBody
      });
    },

    async dispatchPreviewedEmail() {
      try {
        this.setLoading(true, 'Sending email via MailApp...');
        const res = await LevmsApi.call('sendPreviewedEmail', {
          bookId: this.emailModal.bookId,
          targetId: this.emailModal.targetId,
          to: this.emailModal.to,
          cc: this.emailModal.cc,
          subject: this.emailModal.subject,
          body: this.emailModal.body
        });
        this.mailQuotaRemaining = res.remainingDailyQuota;
        const cb = this.emailModal.onSentCallback;
        this.emailModal.open = false;
        this.showInfo('Email sent to ' + this.emailModal.to + '.');
        if (typeof cb === 'function') await cb();
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    }
  }));
});
