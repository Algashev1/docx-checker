import { useEffect, useState } from 'react';
import { useNavigate } from 'react-router-dom';
import { api } from '../api';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const FOLDER_MIME = 'application/vnd.google-apps.folder';

function formatSize(size) {
  if (!size) return '';
  const bytes = Number(size);
  if (!Number.isFinite(bytes)) return '';
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} КБ`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} МБ`;
}

export default function GoogleDrivePage() {
  const navigate = useNavigate();
  const [status, setStatus] = useState(null);
  const [rulesets, setRulesets] = useState([]);
  const [rulesetId, setRulesetId] = useState('');
  const [folderId, setFolderId] = useState(
    () => localStorage.getItem('google_folder_id') || 'root',
  );
  const [files, setFiles] = useState([]);
  const [nextPageToken, setNextPageToken] = useState('');
  const [loading, setLoading] = useState(false);
  const [busyFileId, setBusyFileId] = useState('');
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');

  useEffect(() => {
    const params = new URLSearchParams(window.location.search);
    const google = params.get('google');
    if (google === 'connected') setNotice('Google Диск подключён.');
    if (google === 'error') {
      setError(params.get('message') || 'Не удалось подключить Google Диск.');
    }
    if (google) {
      params.delete('google');
      params.delete('message');
      const query = params.toString();
      window.history.replaceState({}, '', `${window.location.pathname}${query ? `?${query}` : ''}`);
    }

    api
      .googleStatus()
      .then((value) => {
        setStatus(value);
        if (value.connected) loadFiles(folderId);
      })
      .catch((err) => {
        setError(err.message);
        setStatus({ configured: false, connected: false, email: null });
      });

    api
      .listRulesets()
      .then((items) => {
        setRulesets(items);
        if (items.length > 0) setRulesetId(String(items[0].id));
      })
      .catch((err) => setError(err.message));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  async function connect() {
    setError('');
    try {
      const { auth_url: authUrl } = await api.googleStart();
      window.location.assign(authUrl);
    } catch (err) {
      setError(err.message);
    }
  }

  async function disconnect() {
    setError('');
    try {
      await api.googleDisconnect();
      setStatus((prev) => ({ ...prev, connected: false, email: null }));
      setFiles([]);
      setNotice('Google Диск отключён.');
    } catch (err) {
      setError(err.message);
    }
  }

  async function loadFiles(targetFolder = folderId, pageToken = '') {
    setLoading(true);
    setError('');
    try {
      const result = await api.googleFiles(targetFolder, pageToken);
      const combined = pageToken ? [...files, ...result.files] : result.files;
      setFiles(combined);
      setNextPageToken(result.next_page_token || '');
      setFolderId(targetFolder);
      if (targetFolder === 'root') {
        localStorage.removeItem('google_folder_id');
      } else {
        localStorage.setItem('google_folder_id', targetFolder);
      }
    } catch (err) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  }

  async function openFolder(file) {
    await loadFiles(file.id);
  }

  async function checkFile(file) {
    if (!rulesetId) {
      setError('Сначала выберите набор правил.');
      return;
    }
    setBusyFileId(file.id);
    setError('');
    try {
      const imported = await api.googleImport(file.id);
      const result = await api.runCheck({
        document_id: imported.id,
        ruleset_id: Number(rulesetId),
        excluded_pages: [],
      });
      if (folderId === 'root') {
        localStorage.removeItem('google_folder_id');
      } else {
        localStorage.setItem('google_folder_id', folderId);
      }
      navigate(`/checks/${result.check_run.id}`);
    } catch (err) {
      setError(err.message);
    } finally {
      setBusyFileId('');
    }
  }

  if (!status) return <div className="page-loading">Загрузка Google Диска…</div>;

  return (
    <div>
      <h1>Google Диск</h1>
      {error && <div className="error-banner">{error}</div>}
      {notice && <div className="result-banner ok">{notice}</div>}

      <div className="card">
        {!status.configured && (
          <>
            <h2>Интеграция не настроена</h2>
            <p className="muted">
              Задайте переменные окружения <code>GOOGLE_CLIENT_ID</code> и{' '}
              <code>GOOGLE_CLIENT_SECRET</code> для OAuth-клиента Google Cloud, затем
              перезапустите backend. Redirect URI должен совпадать с{' '}
              <code>GOOGLE_REDIRECT_URI</code> — сейчас это{' '}
              <code>{status.redirect_uri}</code>.
            </p>
            <p className="muted">
              Удобнее скопировать <code>.env.example</code> в <code>.env</code> в корне
              проекта, заполнить Google-переменные и перезапустить backend.
            </p>
          </>
        )}

        {status.configured && !status.connected && (
          <>
            <h2>Подключите Google Диск</h2>
            <p className="muted">
              Приложению нужен доступ к папкам и файлам, которые вы разрешите. Токен
              хранится на сервере в зашифрованном виде.
            </p>
            <button type="button" className="btn" onClick={connect}>
              Подключить Google Диск
            </button>
          </>
        )}

        {status.connected && (
          <>
            <div className="drive-header">
              <span>
                Подключён: <strong>{status.email || 'Google-аккаунт'}</strong>
              </span>
              <button type="button" className="btn secondary" onClick={disconnect}>
                Отключить
              </button>
            </div>

            <div className="drive-folder-form">
              <div className="form-field">
                <label>Папка Google Диска</label>
                <input
                  type="text"
                  value={folderId}
                  onChange={(event) => setFolderId(event.target.value)}
                  placeholder="Ссылка на папку или её ID"
                />
              </div>
              <button
                type="button"
                className="btn"
                onClick={() => loadFiles(folderId)}
                disabled={loading}
              >
                {loading ? 'Загружаем…' : 'Показать файлы'}
              </button>
              <button type="button" className="btn secondary" onClick={() => loadFiles('root')}>
                Корень диска
              </button>
            </div>

            <div className="drive-ruleset">
              <label>Набор правил для проверки</label>
              <select value={rulesetId} onChange={(event) => setRulesetId(event.target.value)}>
                {rulesets.map((ruleset) => (
                  <option key={ruleset.id} value={ruleset.id}>
                    {ruleset.name}
                  </option>
                ))}
              </select>
            </div>

            <table className="drive-table">
              <thead>
                <tr>
                  <th>Название</th>
                  <th>Изменён</th>
                  <th>Размер</th>
                  <th />
                </tr>
              </thead>
              <tbody>
                {files.map((file) => {
                  const isFolder = file.mimeType === FOLDER_MIME;
                  const isDocx = file.mimeType === DOCX_MIME || file.name?.toLowerCase().endsWith('.docx');
                  return (
                    <tr key={file.id}>
                      <td>
                        <span className={isFolder ? 'drive-folder' : 'drive-file'}>
                          {isFolder ? '📁' : '📄'} {file.name}
                        </span>
                      </td>
                      <td className="muted">
                        {file.modifiedTime
                          ? new Date(file.modifiedTime).toLocaleDateString('ru-RU')
                          : ''}
                      </td>
                      <td className="muted">{formatSize(file.size)}</td>
                      <td className="drive-actions">
                        {isFolder && (
                          <button type="button" className="link-button" onClick={() => openFolder(file)}>
                            Открыть
                          </button>
                        )}
                        {isDocx && (
                          <button
                            type="button"
                            className="link-button"
                            disabled={busyFileId === file.id}
                            onClick={() => checkFile(file)}
                          >
                            {busyFileId === file.id ? 'Проверяем…' : 'Проверить'}
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>

            {!loading && files.length === 0 && (
              <p className="muted">В этой папке нет файлов или папка пуста.</p>
            )}
            {nextPageToken && (
              <button
                type="button"
                className="btn secondary"
                onClick={() => loadFiles(folderId, nextPageToken)}
                disabled={loading}
              >
                Показать ещё
              </button>
            )}
          </>
        )}
      </div>
    </div>
  );
}
