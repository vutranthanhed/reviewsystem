/**
 * LEVMS v2.2 — CORS-Safe GAS Transport + Auto Client Base URL Sync
 */
window.LevmsApi = {
  async call(action, payload = {}) {
    const url = window.LEVMS_CONFIG.GAS_WEB_APP_URL;
    if (!url || url.indexOf('PASTE_YOUR_') === 0) {
      throw new Error('GAS_WEB_APP_URL is not configured in js/config.js.');
    }

    const sessionToken = localStorage.getItem(window.LEVMS_CONFIG.STORAGE_KEYS.SESSION) || '';
    const liveBaseUrl = window.location.origin + window.location.pathname;

    const bodyObj = Object.assign({}, payload, {
      action: action,
      clientBaseUrl: liveBaseUrl,
      sessionToken: payload.sessionToken !== undefined ? payload.sessionToken : sessionToken
    });

    const response = await fetch(url, {
      method: 'POST',
      headers: {
        'Content-Type': 'text/plain;charset=utf-8'
      },
      body: JSON.stringify(bodyObj)
    });

    if (!response.ok) {
      throw new Error('Network error (' + response.status + ') communicating with backend.');
    }

    const data = await response.json();
    if (!data.ok) {
      const err = new Error(data.message || 'Backend error');
      err.code = data.error || 'API_ERROR';
      throw err;
    }
    return data;
  },

  fileToBase64(file) {
    return new Promise((resolve, reject) => {
      if (file.size > window.LEVMS_CONFIG.LIMITS.MAX_FILE_BYTES) {
        return reject(new Error('File exceeds the 15 MB size limit.'));
      }
      const reader = new FileReader();
      reader.onload = () => {
        const result = String(reader.result || '');
        const commaIdx = result.indexOf(',');
        resolve(commaIdx !== -1 ? result.slice(commaIdx + 1) : result);
      };
      reader.onerror = () => reject(new Error('Failed to read local file.'));
      reader.readAsDataURL(file);
    });
  },

  triggerBase64Download(base64, filename, mimeType) {
    const binaryStr = atob(base64);
    const len = binaryStr.length;
    const bytes = new Uint8Array(len);
    for (let i = 0; i < len; i++) {
      bytes[i] = binaryStr.charCodeAt(i);
    }
    const blob = new Blob([bytes], { type: mimeType || 'application/octet-stream' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = filename || 'download';
    document.body.appendChild(link);
    link.click();
    setTimeout(() => {
      URL.revokeObjectURL(link.href);
      link.remove();
    }, 500);
  },

  generateImmutableFieldId() {
    const chars = 'abcdefghjkmnpqrstuvwxyz23456789';
    let suffix = '';
    const randomValues = new Uint8Array(6);
    crypto.getRandomValues(randomValues);
    for (let i = 0; i < 6; i++) {
      suffix += chars[randomValues[i] % chars.length];
    }
    return 'f_' + suffix;
  }
};
