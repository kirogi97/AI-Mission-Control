import { useEffect, useState } from 'react';

function App() {
  const [modules, setModules] = useState([]);
  const [status, setStatus] = useState('Loading...');

  useEffect(() => {
    fetch('http://127.0.0.1:8000/api/modules')
      .then((res) => res.json())
      .then((data) => {
        setModules(data.modules);
        setStatus(data.message);
      })
      .catch(() => {
        setStatus('Backend not reachable. Start FastAPI first.');
      });
  }, []);

  return (
    <div className="app-shell">
      <header className="hero">
        <div>
          <p className="eyebrow">AI Mission Control</p>
          <h1>Launch your AI career from one command center.</h1>
          <p className="subtitle">A React + FastAPI experience for dashboards, applications, learning, and growth tracking.</p>
        </div>
      </header>

      <section className="panel">
        <div className="panel-header">
          <h2>System Status</h2>
          <span className="status-pill">{status}</span>
        </div>
        <div className="module-grid">
          {modules.map((module) => (
            <article className="module-card" key={module.name}>
              <h3>{module.name}</h3>
              <p>{module.description}</p>
              <span>{module.status}</span>
            </article>
          ))}
        </div>
      </section>
    </div>
  );
}

export default App;
