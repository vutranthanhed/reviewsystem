/**
 * LEVMS v2.1 — Phase 2 Alpine.js Application Store
 * Covers: Auth/OTP Recovery, Multi-Role Switcher, Public Catalog Shell,
 * Book Manager, Co-Editors, Immutable Form Builders (`f_xxxx`),
 * Public Template File Manager, Editable Email Templates & Email Preview Modal.
 */
document.addEventListener('alpine:init', () => {
  Alpine.data('levmsApp', () => ({
    config: window.LEVMS_CONFIG,
    loading: false,
    loadingMessage: 'Loading...',
    banner: { type: '', text: '' }, // type: 'info' | 'error'

    // Navigation & Auth State
    activeTopView: 'PUBLIC', // 'PUBLIC' | 'LOGIN' | 'EDITOR' | 'AUTHOR' | 'REVIEWER'
    workspace: null,         // Populated when signed in
    mailQuotaRemaining: null,

    // Login / 6-Digit OTP State
    authForm: {
      email: '',
      otp: '',
      otpStep: false
    },

    // Public Hub State
    publicBooks: [],
    selectedPublicBook: null,

    // Editor Workspace State
    editorBooks: [],
    activeBookId: '',
    editorSubTab: 'SETTINGS', // 'SETTINGS' | 'COEDITORS' | 'ABS_BUILDER' | 'REV_BUILDER' | 'TEMPLATES' | 'WORKFLOW'

    // Book Form State (Create / Edit)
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
    tplUpload: {
      label: '',
      file: null
    },

    // Co-Editors State
    bookCoEditors: [],
    coEditorForm: {
      email: '',
      fullName: '',
      affiliation: ''
    },

    // Dynamic Form Builders State (`Abstract` & `Review`)
    builderFields: [],
    builderDirty: false,

    // Email Templates State
    emailTemplatesScope: 'BOOK', // 'BOOK' | 'GLOBAL_DEFAULT'
    emailTemplates: [],
    editingTemplate: null,

    // Semi-Automated Preview & Send Email Modal (Section 8)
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

      // 1. Magic Link Handler (`?token=...`)
      if (magicToken) {
        await this.consumeMagicLink(magicToken, target);
        window.history.replaceState({}, document.title, window.location.pathname);
        return;
      }

      // 2. Restore Existing Session (`levms_v1_session`)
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

      // 3. Direct Unlisted/Public Book URL (`?book=EMI27`)
      if (directBookRef) {
        this.activeTopView = 'PUBLIC';
        await this.openPublicBook(directBookRef);
        return;
      }

      // 4. Default Landing View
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
    // UI HELPERS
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
      const base = window.location.origin + window.location.pathname;
      return base + '?book=' + encodeURIComponent(b.bookCode);
    },

    copyText(txt) {
      navigator.clipboard.writeText(txt);
      this.showInfo('Copied URL to clipboard: ' + txt);
    },

    // ========================================================================
    // PUBLIC HUB & DIRECT BOOK VIEW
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
      try {
        this.setLoading(true, 'Loading volume details...');
        const res = await LevmsApi.call('getPublicBookDetail', { bookRef: bookRef, sessionToken: '' });
        this.selectedPublicBook = res.book;
        this.activeTopView = 'PUBLIC';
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
    // AUTHENTICATION, OTP RECOVERY & MULTI-ROLE SWITCHER
    // ========================================================================

    applyAuthenticatedWorkspace(ws, quota) {
      this.workspace = ws;
      if (quota !== undefined && quota !== null) {
        this.mailQuotaRemaining = quota;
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
          await this.switchWorkspace('AUTHOR');
        } else if (res.matchedContext && res.matchedContext.role === 'REVIEWER') {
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
        this.setLoading(false);
        await this.loadPublicHub();
      }
    },

    // ========================================================================
    // EDITOR WORKSPACE: BOOK MANAGER & PUBLIC FILES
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
        this.setLoading(true, 'Saving volume settings & verifying Drive folders...');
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

    // ========================================================================
    // CO-EDITORS MANAGER
    // ========================================================================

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

    // ========================================================================
    // IMMUTABLE-ID (`f_xxxx`) GOOGLE-FORMS-STYLE BUILDERS
    // ========================================================================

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

      if (hasExistingData) {
        this.builderFields[idx].archived = !this.builderFields[idx].archived;
      } else {
        this.builderFields.splice(idx, 1);
      }
      this.builderDirty = true;
    },

    updateFieldOptionsCsv(field, rawText) {
      field.options = String(rawText || '')
        .split('\n')
        .map(s => s.trim())
        .filter(Boolean);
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
        if (schemaType === 'ABSTRACT') {
          this.currentEditorBook.abstractSchema = res.schema;
        } else {
          this.currentEditorBook.reviewSchema = res.schema;
        }
        this.builderDirty = false;
        this.showInfo(schemaType + ' form schema saved with immutable field IDs.');
      } catch (err) {
        this.showError(err);
      } finally {
        this.setLoading(false);
      }
    },

    // ========================================================================
    // EMAIL TEMPLATES & PREVIEW-AND-SEND MODAL
    // ========================================================================

    async loadEmailTemplates() {
      const targetBookId = this.emailTemplatesScope === 'GLOBAL_DEFAULT'
        ? 'GLOBAL_DEFAULT'
        : this.activeBookId;
      try {
        this.setLoading(true, 'Loading email templates...');
        const res = await LevmsApi.call('listEmailTemplates', { bookId: targetBookId });
        this.emailTemplates = res.templates || [];
        this.editingTemplate = this.emailTemplates[0]
          ? JSON.parse(JSON.stringify(this.emailTemplates[0]))
          : null;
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
      const targetBookId = this.emailTemplatesScope === 'GLOBAL_DEFAULT'
        ? 'GLOBAL_DEFAULT'
        : this.activeBookId;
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
        .replace(/\{\{SubmissionID\}\}/g, b ? (b.bookCode + '-Ch01') : 'BOOK27-Ch01');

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
