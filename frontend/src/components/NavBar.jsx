import { NavLink, useNavigate } from 'react-router-dom';
import { useAuth } from '../AuthContext.jsx';

export default function NavBar() {
  const { user, logout } = useAuth();
  const navigate = useNavigate();

  function handleLogout() {
    logout();
    navigate('/login');
  }

  return (
    <header className="navbar">
      <NavLink to="/dashboard" className="navbar-brand">
        ГОСТ Р 7.32 — проверка отчётов
      </NavLink>
      <nav className="navbar-links">
        {user && (
          <>
            <NavLink to="/dashboard" className={({ isActive }) => (isActive ? 'active' : '')}>
              Личный кабинет
            </NavLink>
            <NavLink to="/history" className={({ isActive }) => (isActive ? 'active' : '')}>
              История проверок
            </NavLink>
            <NavLink to="/google" className={({ isActive }) => (isActive ? 'active' : '')}>
              Google Диск
            </NavLink>
            {user.role === 'admin' && (
              <NavLink to="/admin" className={({ isActive }) => (isActive ? 'active' : '')}>
                Администрирование
              </NavLink>
            )}
          </>
        )}
      </nav>
      <div className="navbar-user">
        {user ? (
          <>
            <span>
              {user.full_name || user.email} {user.role === 'admin' ? '(админ)' : ''}
            </span>
            <button className="btn secondary" onClick={handleLogout}>
              Выйти
            </button>
          </>
        ) : (
          <>
            <NavLink to="/login">Вход</NavLink>
            <NavLink to="/register" className="btn">
              Регистрация
            </NavLink>
          </>
        )}
      </div>
    </header>
  );
}
