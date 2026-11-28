const TOKEN_KEY = 'gost_checker_token';

export function getToken() {
  return localStorage.getItem(TOKEN_KEY);
}

export function setToken(token) {
  if (token) {
    localStorage.setItem(TOKEN_KEY, token);
  } else {
    localStorage.removeItem(TOKEN_KEY);
  }
}

async function request(path, { method = 'GET', body, isForm = false } = {}) {
  const headers = {};
  const token = getToken();
  if (token) headers['Authorization'] = `Bearer ${token}`;
  if (!isForm && body !== undefined) headers['Content-Type'] = 'application/json';

  const res = await fetch(`/api${path}`, {
    method,
    headers,
    body: body === undefined ? undefined : isForm ? body : JSON.stringify(body),
  });

  let data = null;
  const text = await res.text();
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = text;
    }
  }

  if (!res.ok) {
    const message = (data && data.detail) || `Ошибка запроса (${res.status})`;
    throw new Error(typeof message === 'string' ? message : JSON.stringify(message));
  }
  return data;
}

export const api = {
  register: (payload) => request('/auth/register', { method: 'POST', body: payload }),
  login: (payload) => request('/auth/login', { method: 'POST', body: payload }),
  me: () => request('/auth/me'),

  listRulesets: () => request('/rulesets'),

  uploadDocument: (file) => {
    const form = new FormData();
    form.append('file', file);
    return request('/documents', { method: 'POST', body: form, isForm: true });
  },
  listDocuments: (all = false) => request(`/documents${all ? '?all=true' : ''}`),
  getDocument: (id) => request(`/documents/${id}`),
  getDocumentPdfBytes: async (id) => {
    const token = getToken();
    const headers = token ? { Authorization: `Bearer ${token}` } : {};
    const res = await fetch(`/api/documents/${id}/pdf`, { headers });
    if (!res.ok) return null;
    return res.arrayBuffer();
  },

  runCheck: (payload) => request('/checks', { method: 'POST', body: payload }),
  listChecks: (all = false) => request(`/checks${all ? '?all=true' : ''}`),
  getCheck: (id) => request(`/checks/${id}`),
  setIssueIgnored: (checkId, issueId, ignored) =>
    request(`/checks/${checkId}/issues/${issueId}`, {
      method: 'PATCH',
      body: { ignored },
    }),
  getCommentedDocx: async (id) => {
    const token = getToken();
    const headers = token ? { Authorization: `Bearer ${token}` } : {};
    const res = await fetch(`/api/checks/${id}/commented-docx`, { headers });
    if (!res.ok) {
      let detail = `Не удалось скачать документ (${res.status})`;
      const text = await res.text();
      if (text) {
        try {
          const data = JSON.parse(text);
          if (data?.detail) detail = data.detail;
        } catch {
          detail = text;
        }
      }
      throw new Error(detail);
    }
    return res.blob();
  },
  getCommentedPdf: async (id) => {
    const token = getToken();
    const headers = token ? { Authorization: `Bearer ${token}` } : {};
    const res = await fetch(`/api/checks/${id}/commented-pdf`, { headers });
    if (!res.ok) {
      let detail = `Не удалось построить PDF (${res.status})`;
      const text = await res.text();
      if (text) {
        try {
          const data = JSON.parse(text);
          if (data?.detail) detail = data.detail;
        } catch {
          detail = text;
        }
      }
      throw new Error(detail);
    }
    return res.arrayBuffer();
  },

  googleStatus: () => request('/google/status'),
  googleStart: () => request('/google/oauth/start'),
  googleDisconnect: () => request('/google/disconnect', { method: 'DELETE' }),
  googleFiles: (folderId, pageToken = '') =>
    request(
      `/google/files?folder_id=${encodeURIComponent(folderId || 'root')}${
        pageToken ? `&page_token=${encodeURIComponent(pageToken)}` : ''
      }`,
    ),
  googleImport: (fileId) =>
    request('/google/import', { method: 'POST', body: { file_id: fileId } }),
  googleSaveCheck: (checkId, folderId) =>
    request(`/google/checks/${checkId}/save`, {
      method: 'POST',
      body: { folder_id: folderId },
    }),

  adminListUsers: () => request('/admin/users'),
  adminUpdateUser: (id, payload) => request(`/admin/users/${id}`, { method: 'PATCH', body: payload }),
  adminListRulesets: () => request('/admin/rulesets'),
  adminUpdateRule: (id, payload) => request(`/admin/rules/${id}`, { method: 'PATCH', body: payload }),
};
