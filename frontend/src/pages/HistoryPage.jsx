import { useEffect, useState } from 'react';
import { useNavigate } from 'react-router-dom';
import { useAuth } from '../AuthContext.jsx';
import { api } from '../api';

export default function HistoryPage() {
  const { user } = useAuth();
  const navigate = useNavigate();
  const [checks, setChecks] = useState([]);
  const [error, setError] = useState('');
  const [showAll, setShowAll] = useState(false);

  useEffect(() => {
    api
      .listChecks(showAll)
      .then(setChecks)
      .catch((err) => setError(err.message));
  }, [showAll]);

  return (
    <div>
      <h1>История проверок</h1>
      {error && <div className="error-banner">{error}</div>}

      {user?.role === 'admin' && (
        <div className="form-field" style={{ maxWidth: 320 }}>
          <label>
            <input
              type="checkbox"
              checked={showAll}
              onChange={(e) => setShowAll(e.target.checked)}
              style={{ marginRight: 8 }}
            />
            Показать проверки всех пользователей
          </label>
        </div>
      )}

      <table className="data-table">
        <thead>
          <tr>
            <th>Дата</th>
            <th>Файл</th>
            <th>Набор правил</th>
            <th>Результат</th>
            <th>Ошибки</th>
            <th>Предупреждения</th>
            <th>Инфо</th>
            {showAll && <th>Пользователь</th>}
          </tr>
        </thead>
        <tbody>
          {checks.map((c) => (
            <tr key={c.id} className="clickable" onClick={() => navigate(`/checks/${c.id}`)}>
              <td>{new Date(c.created_at).toLocaleString('ru-RU')}</td>
              <td>{c.document_filename}</td>
              <td>{c.ruleset_name}</td>
              <td>
                {c.result === 'ok' ? (
                  <span className="badge" style={{ background: '#57b975', color: 'white' }}>
                    ОК
                  </span>
                ) : (
                  <span className="badge error">Есть замечания</span>
                )}
              </td>
              <td>{c.summary?.errors ?? 0}</td>
              <td>{c.summary?.warnings ?? 0}</td>
              <td>{c.summary?.info ?? 0}</td>
              {showAll && <td>{c.requested_by_email}</td>}
            </tr>
          ))}
        </tbody>
      </table>
      {checks.length === 0 && <p className="muted">Проверок пока нет.</p>}
    </div>
  );
}
