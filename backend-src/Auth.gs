/**
 * ============================================================================
 * Auth.gs — Zero-Email Password Auth, Optional OTP, Sessions & Role Guards
 * ============================================================================
 */

function hashPassword_(plainPassword, salt) {
  return sha256Hex_(salt + '::LEVMS_V23::' + plainPassword);
}

function bootstrapInitialAdminAccount_(ss, email, fullName, initialPassword) {
  const users = readTable_(ss, 'Users');
  const existing = users.find(function(u) {
    return String(u.Email).trim().toLowerCase() === email;
  });
  if (existing) {
    const roles = safeJsonParse_(existing.RolesJSON, []);
    if (roles.indexOf('ADMIN') === -1) roles.push('ADMIN');
    if (roles.indexOf('LEAD_EDITOR') === -1) roles.push('LEAD_EDITOR');
    existing.RolesJSON = JSON.stringify(roles);
    if (!existing.PasswordHash) {
      const salt = randomToken_(16);
      existing.PasswordSalt = salt;
      existing.PasswordHash = hashPassword_(initialPassword, salt);
    }
    updateRowObject_(ss, 'Users', existing._rowIndex, existing);
    return;
  }

  const salt = randomToken_(16);
  appendRowObject_(ss, 'Users', {
    UserID: 'USR-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
    Email: email,
    FullName: fullName,
    Affiliation: FIRST_TIME_SETUP.INSTITUTION_OR_GROUP_NAME || '',
    RolesJSON: JSON.stringify(['ADMIN', 'LEAD_EDITOR', 'AUTHOR']),
    PasswordHash: hashPassword_(initialPassword, salt),
    PasswordSalt: salt,
    SessionTokenHash: '',
    SessionExpiresAt: '',
    OTPCodeHash: '',
    OTPExpiresAt: '',
    FailedAttempts: 0,
    LockedUntil: '',
    CreatedAt: nowIso_(),
    LastLoginAt: ''
  });
}

function requireSession_(ss, sessionToken) {
  if (!sessionToken) throw new Error('Authentication required. Please sign in.');
  const tokenHash = sha256Hex_(String(sessionToken));
  const users = readTable_(ss, 'Users');
  const nowMs = Date.now();
  const user = users.find(function(u) {
    return u.SessionTokenHash === tokenHash && u.SessionExpiresAt && new Date(u.SessionExpiresAt).getTime() > nowMs;
  });
  if (!user) throw new Error('Your session has expired. Please sign in again.');
  user.roles = safeJsonParse_(user.RolesJSON, ['AUTHOR']);
  user.emailNorm = String(user.Email).trim().toLowerCase();
  return user;
}

function handleLoginPassword_(ss, payload) {
  const email = String(payload.email || '').trim().toLowerCase();
  const password = String(payload.password || '');
  if (!email || !password) throw new Error('Email and password are required.');

  const users = readTable_(ss, 'Users');
  const user = users.find(function(u) { return String(u.Email).trim().toLowerCase() === email; });
  if (!user) throw new Error('Invalid email or password.');

  if (user.LockedUntil && new Date(user.LockedUntil).getTime() > Date.now()) {
    throw new Error('Account temporarily locked after repeated failed attempts. Please wait 15 minutes or use OTP.');
  }

  if (!user.PasswordHash || !user.PasswordSalt) {
    throw new Error('No password is set on this account yet. Use "Email One-Time Code (OTP)" once, then set a password.');
  }

  const candidate = hashPassword_(password, user.PasswordSalt);
  if (candidate !== user.PasswordHash) {
    const fails = Number(user.FailedAttempts || 0) + 1;
    user.FailedAttempts = fails;
    if (fails >= 6) {
      user.LockedUntil = new Date(Date.now() + 15 * 60 * 1000).toISOString();
    }
    updateRowObject_(ss, 'Users', user._rowIndex, user);
    throw new Error('Invalid email or password.');
  }

  const rawSession = randomToken_(36);
  user.SessionTokenHash = sha256Hex_(rawSession);
  user.SessionExpiresAt = new Date(Date.now() + 7 * 24 * 3600 * 1000).toISOString();
  user.FailedAttempts = 0;
  user.LockedUntil = '';
  user.LastLoginAt = nowIso_();
  updateRowObject_(ss, 'Users', user._rowIndex, user);

  return {
    ok: true,
    sessionToken: rawSession,
    user: sanitizeUserForClient_(user)
  };
}

function handleRequestOtp_(ss, payload) {
  const email = String(payload.email || '').trim().toLowerCase();
  if (!email || email.indexOf('@') === -1) throw new Error('Enter a valid email address.');

  const users = readTable_(ss, 'Users');
  let user = users.find(function(u) { return String(u.Email).trim().toLowerCase() === email; });

  // Auto-create AUTHOR record if email matches an existing submission
  if (!user) {
    const abstracts = readTable_(ss, 'Abstracts');
    const matchAbs = abstracts.find(function(a) {
      return String(a.CorrespondingEmail).trim().toLowerCase() === email;
    });
    if (!matchAbs) {
      throw new Error('No registered account or chapter submission found for this email.');
    }
    const newRow = {
      UserID: 'USR-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
      Email: email,
      FullName: matchAbs.CorrespondingName || email,
      Affiliation: matchAbs.Affiliation || '',
      RolesJSON: JSON.stringify(['AUTHOR']),
      PasswordHash: '',
      PasswordSalt: '',
      SessionTokenHash: '',
      SessionExpiresAt: '',
      OTPCodeHash: '',
      OTPExpiresAt: '',
      FailedAttempts: 0,
      LockedUntil: '',
      CreatedAt: nowIso_(),
      LastLoginAt: ''
    };
    appendRowObject_(ss, 'Users', newRow);
    const refreshed = readTable_(ss, 'Users');
    user = refreshed.find(function(u) { return String(u.Email).trim().toLowerCase() === email; });
  }

  const code = String(Math.floor(100000 + Math.random() * 900000));
  user.OTPCodeHash = sha256Hex_(email + '::OTP::' + code);
  user.OTPExpiresAt = new Date(Date.now() + 15 * 60 * 1000).toISOString();
  updateRowObject_(ss, 'Users', user._rowIndex, user);

  const mailRes = sendQuotaSafeEmail_({
    to: email,
    subject: '[LEVMS] Your One-Time Sign-In Code: ' + code,
    body: 'Hello ' + (user.FullName || '') + ',\n\nYour one-time sign-in code is: ' + code + '\n\nThis code expires in 15 minutes. Tip: Once signed in, set a permanent password under Account Security so future logins require zero emails.\n',
    senderName: 'LEVMS Editorial Portal'
  });

  if (!mailRes.sent) {
    throw new Error('Unable to send OTP email because daily Gmail quota is exhausted. Please sign in with your password or contact the Lead Editor.');
  }

  return { ok: true, message: 'A 6-digit sign-in code has been sent to ' + email + '.' };
}

function handleVerifyOtp_(ss, payload) {
  const email = String(payload.email || '').trim().toLowerCase();
  const code = String(payload.otpCode || '').trim();
  if (!email || !code) throw new Error('Email and 6-digit code are required.');

  const users = readTable_(ss, 'Users');
  const user = users.find(function(u) { return String(u.Email).trim().toLowerCase() === email; });
  if (!user || !user.OTPCodeHash || !user.OTPExpiresAt) {
    throw new Error('No active one-time code found. Please request a new code.');
  }
  if (new Date(user.OTPExpiresAt).getTime() < Date.now()) {
    throw new Error('This code has expired. Please request a new code.');
  }
  if (sha256Hex_(email + '::OTP::' + code) !== user.OTPCodeHash) {
    throw new Error('Incorrect verification code.');
  }

  const rawSession = randomToken_(36);
  user.SessionTokenHash = sha256Hex_(rawSession);
  user.SessionExpiresAt = new Date(Date.now() + 7 * 24 * 3600 * 1000).toISOString();
  user.OTPCodeHash = '';
  user.OTPExpiresAt = '';
  user.FailedAttempts = 0;
  user.LockedUntil = '';
  user.LastLoginAt = nowIso_();
  updateRowObject_(ss, 'Users', user._rowIndex, user);

  return {
    ok: true,
    sessionToken: rawSession,
    user: sanitizeUserForClient_(user)
  };
}

function handleChangePassword_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const newPassword = String(payload.newPassword || '');
  if (newPassword.length < 8) throw new Error('New password must be at least 8 characters.');

  const salt = randomToken_(16);
  actor.PasswordSalt = salt;
  actor.PasswordHash = hashPassword_(newPassword, salt);
  updateRowObject_(ss, 'Users', actor._rowIndex, actor);
  appendAudit_(ss, actor.emailNorm, 'PASSWORD_CHANGED', actor.UserID, '', 'User updated account password.');
  return { ok: true, message: 'Password updated successfully.' };
}

function handleLogout_(ss, payload) {
  try {
    const actor = requireSession_(ss, payload.sessionToken);
    actor.SessionTokenHash = '';
    actor.SessionExpiresAt = '';
    updateRowObject_(ss, 'Users', actor._rowIndex, actor);
  } catch (e) {}
  return { ok: true };
}

function handleUpsertUserAccount_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const isAdmin = actor.roles.indexOf('ADMIN') !== -1;
  const isLead = actor.roles.indexOf('LEAD_EDITOR') !== -1;
  if (!isAdmin && !isLead) {
    throw new Error('Only Administrators or Lead Editors can create or update editor/user accounts.');
  }

  const targetEmail = String(payload.email || '').trim().toLowerCase();
  const fullName = String(payload.fullName || '').trim();
  const affiliation = String(payload.affiliation || '').trim();
  const tempPassword = String(payload.tempPassword || '');
  const bookCode = String(payload.bookCode || '').trim().toUpperCase();
  let requestedRoles = Array.isArray(payload.roles) ? payload.roles : ['CO_EDITOR'];

  if (!targetEmail || targetEmail.indexOf('@') === -1 || !fullName) {
    throw new Error('Valid email and full name are required.');
  }
  if (!isAdmin) {
    // Lead Editors can grant CO_EDITOR / AUTHOR / REVIEWER, not ADMIN
    requestedRoles = requestedRoles.filter(function(r) { return r !== 'ADMIN'; });
  }

  const users = readTable_(ss, 'Users');
  let user = users.find(function(u) { return String(u.Email).trim().toLowerCase() === targetEmail; });

  if (!user) {
    if (tempPassword && tempPassword.length < 8) {
      throw new Error('Temporary password must be at least 8 characters.');
    }
    const salt = tempPassword ? randomToken_(16) : '';
    const hash = tempPassword ? hashPassword_(tempPassword, salt) : '';
    appendRowObject_(ss, 'Users', {
      UserID: 'USR-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
      Email: targetEmail,
      FullName: fullName,
      Affiliation: affiliation,
      RolesJSON: JSON.stringify(requestedRoles),
      PasswordHash: hash,
      PasswordSalt: salt,
      SessionTokenHash: '',
      SessionExpiresAt: '',
      OTPCodeHash: '',
      OTPExpiresAt: '',
      FailedAttempts: 0,
      LockedUntil: '',
      CreatedAt: nowIso_(),
      LastLoginAt: ''
    });
  } else {
    const merged = safeJsonParse_(user.RolesJSON, []);
    requestedRoles.forEach(function(r) {
      if (merged.indexOf(r) === -1) merged.push(r);
    });
    user.FullName = fullName || user.FullName;
    user.Affiliation = affiliation || user.Affiliation;
    user.RolesJSON = JSON.stringify(merged);
    if (tempPassword) {
      if (tempPassword.length < 8) throw new Error('Temporary password must be at least 8 characters.');
      const salt = randomToken_(16);
      user.PasswordSalt = salt;
      user.PasswordHash = hashPassword_(tempPassword, salt);
    }
    updateRowObject_(ss, 'Users', user._rowIndex, user);
  }

  // Optionally scope Co-Editor or Lead Editor directly onto a Book
  if (bookCode) {
    const books = readTable_(ss, 'Books');
    const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === bookCode; });
    if (book) {
      if (requestedRoles.indexOf('CO_EDITOR') !== -1) {
        const coList = safeJsonParse_(book.CoEditorEmailsJSON, []);
        if (coList.indexOf(targetEmail) === -1) coList.push(targetEmail);
        book.CoEditorEmailsJSON = JSON.stringify(coList);
      }
      if (isAdmin && requestedRoles.indexOf('LEAD_EDITOR') !== -1) {
        const leadList = safeJsonParse_(book.LeadEditorEmailsJSON, []);
        if (leadList.indexOf(targetEmail) === -1) leadList.push(targetEmail);
        book.LeadEditorEmailsJSON = JSON.stringify(leadList);
      }
      book.UpdatedAt = nowIso_();
      updateRowObject_(ss, 'Books', book._rowIndex, book);
    }
  }

  appendAudit_(ss, actor.emailNorm, 'UPSERT_USER', targetEmail, bookCode, 'Roles: ' + requestedRoles.join(','));
  return { ok: true, message: 'Account saved for ' + targetEmail + '.' };
}

function handleListUsers_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  if (actor.roles.indexOf('ADMIN') === -1 && actor.roles.indexOf('LEAD_EDITOR') === -1) {
    throw new Error('Access denied.');
  }
  const users = readTable_(ss, 'Users').map(sanitizeUserForClient_);
  return { ok: true, users: users };
}

function handleGetSystemHealth_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const props = PropertiesService.getScriptProperties();
  return {
    ok: true,
    version: LEVMS_VERSION,
    frontendUrl: props.getProperty('FRONTEND_URL') || '',
    spreadsheetUrl: ss.getUrl(),
    remainingEmailQuota: MailApp.getRemainingDailyQuota(),
    isAdmin: actor.roles.indexOf('ADMIN') !== -1
  };
}

function handleSyncFrontendUrl_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  if (actor.roles.indexOf('ADMIN') === -1) throw new Error('Only Admin can update FRONTEND_URL.');
  const newUrl = String(payload.frontendUrl || '').trim();
  if (!newUrl.startsWith('http') || newUrl.indexOf('yourusername.github.io') !== -1) {
    throw new Error('Invalid frontend URL.');
  }
  const normalized = newUrl.replace(/\/?$/, '/');
  PropertiesService.getScriptProperties().setProperty('FRONTEND_URL', normalized);
  appendAudit_(ss, actor.emailNorm, 'SYNC_FRONTEND_URL', normalized, 'SYSTEM', 'Updated FRONTEND_URL');
  return { ok: true, frontendUrl: normalized };
}

function sanitizeUserForClient_(u) {
  return {
    userId: u.UserID,
    email: String(u.Email).trim().toLowerCase(),
    fullName: u.FullName,
    affiliation: u.Affiliation,
    roles: safeJsonParse_(u.RolesJSON, ['AUTHOR']),
    hasPassword: Boolean(u.PasswordHash),
    lastLoginAt: u.LastLoginAt || ''
  };
}
