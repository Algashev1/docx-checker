import { useEffect, useState } from 'react';
import { api } from '../api';

const SEVERITY_OPTIONS = ['error', 'warning', 'info'];
const SEVERITY_LABEL = { error: 'Ошибка', warning: 'Предупреждение', info: 'Инфо' };

function UsersTab() {
  const [users, setUsers] = useState([]);
  const [error, setError] = useState('');

  function load() {
    api
      .adminListUsers()
      .then(setUsers)
      .catch((err) => setError(err.message));
  }

  useEffect(load, []);

  async function toggleActive(u) {
    try {
      await api.adminUpdateUser(u.id, { is_active: !u.is_active });
      load();
    } catch (err) {
      setError(err.message);
    }
  }

  async function toggleRole(u) {
    try {
      await api.adminUpdateUser(u.id, { role: u.role === 'admin' ? 'user' : 'admin' });
      load();
    } catch (err) {
      setError(err.message);
    }
  }

  return (
    <div>
      {error && <div className="error-banner">{error}</div>}
      <table className="data-table">
        <thead>
          <tr>
            <th>Email</th>
            <th>Имя</th>
            <th>Роль</th>
            <th>Активен</th>
            <th></th>
          </tr>
        </thead>
        <tbody>
          {users.map((u) => (
            <tr key={u.id}>
              <td>{u.email}</td>
              <td>{u.full_name}</td>
              <td>{u.role === 'admin' ? 'Администратор' : 'Пользователь'}</td>
              <td>{u.is_active ? 'Да' : 'Нет'}</td>
              <td style={{ display: 'flex', gap: 8 }}>
                <button className="btn secondary" onClick={() => toggleRole(u)}>
                  {u.role === 'admin' ? 'Снять админ.' : 'Сделать админом'}
                </button>
                <button className="btn secondary" onClick={() => toggleActive(u)}>
                  {u.is_active ? 'Отключить' : 'Включить'}
                </button>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function RuleSetsTab() {
  const [rulesets, setRulesets] = useState([]);
  const [error, setError] = useState('');

  function load() {
    api
      .adminListRulesets()
      .then(setRulesets)
      .catch((err) => setError(err.message));
  }

  useEffect(load, []);

  async function toggleRule(rule) {
    try {
      await api.adminUpdateRule(rule.id, { is_enabled: !rule.is_enabled });
      load();
    } catch (err) {
      setError(err.message);
    }
  }

  async function changeSeverity(rule, severity) {
    try {
      await api.adminUpdateRule(rule.id, { default_severity: severity });
      load();
    } catch (err) {
      setError(err.message);
    }
  }

  return (
    <div>
      {error && <div className="error-banner">{error}</div>}
      {rulesets.map((rs) => (
        <div className="card ruleset-card" key={rs.id}>
          <h2>{rs.name}</h2>
          <p className="muted">{rs.description}</p>
          {rs.rules.length === 0 && (
            <p className="muted">В этом наборе правил пока нет ни одного правила.</p>
          )}
          {rs.rules.map((rule) => (
            <div className="rule-row" key={rule.id}>
              <div>
                <div className="rule-name">{rule.name}</div>
                <div className="rule-desc">
                  {rule.description} · код: <code>{rule.code}</code>
                </div>
              </div>
              <div style={{ display: 'flex', gap: 12, alignItems: 'center' }}>
                <select
                  value={rule.default_severity}
                  onChange={(e) => changeSeverity(rule, e.target.value)}
                >
                  {SEVERITY_OPTIONS.map((s) => (
                    <option key={s} value={s}>
                      {SEVERITY_LABEL[s]}
                    </option>
                  ))}
                </select>
                <label style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                  <input
                    type="checkbox"
                    checked={rule.is_enabled}
                    onChange={() => toggleRule(rule)}
                  />
                  Включено
                </label>
              </div>
            </div>
          ))}
        </div>
      ))}
    </div>
  );
}

export default function AdminPage() {
  const [tab, setTab] = useState('users');

  return (
    <div>
      <h1>Панель администратора</h1>
      <div className="tabs">
        <button
          className={`tab-btn${tab === 'users' ? ' active' : ''}`}
          onClick={() => setTab('users')}
        >
          Пользователи
        </button>
        <button
          className={`tab-btn${tab === 'rulesets' ? ' active' : ''}`}
          onClick={() => setTab('rulesets')}
        >
          Наборы правил
        </button>
      </div>
      {tab === 'users' ? <UsersTab /> : <RuleSetsTab />}
    </div>
  );
}
