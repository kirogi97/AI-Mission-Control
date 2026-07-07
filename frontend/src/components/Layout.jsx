import { Outlet, NavLink } from 'react-router-dom';

function Layout() {
  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div>
          <p className="eyebrow">AI Mission Control</p>
          <h2>Command Center</h2>
          <p className="subtitle">Positioning your AI career moves with clarity.</p>
        </div>
        <nav className="nav-links">
          <NavLink to="/" end>Dashboard</NavLink>
          <NavLink to="/analytics">Analytics</NavLink>
        </nav>
      </aside>
      <main className="main-panel">
        <Outlet />
      </main>
    </div>
  );
}

export default Layout;
