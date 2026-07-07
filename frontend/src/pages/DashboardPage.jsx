import { useEffect, useState } from 'react';

function DashboardPage() {
  const [summary, setSummary] = useState(null);
  const [error, setError] = useState('');

  useEffect(() => {
    fetch('http://127.0.0.1:8000/api/summary', {
      headers: { Authorization: 'Basic ' + btoa('aiuser:aimissioncontrol') },
    })
      .then((res) => {
        if (!res.ok) {
          throw new Error('Unable to load summary');
        }
        return res.json();
      })
      .then((data) => setSummary(data))
      .catch(() => setError('Unable to reach the mission backend.'));
  }, []);

  if (!summary && !error) return <div className="panel">Loading dashboard...</div>;
  if (error) return <div className="panel">{error}</div>;

  return (
    <div>
      <header className="hero compact">
        <div>
          <p className="eyebrow">Mission Overview</p>
          <h1>Everything you need to grow your AI career.</h1>
          <p className="subtitle">Applications, interviews, earnings, and learning progress in one polished workspace.</p>
        </div>
      </header>

      <section className="stats-grid">
        <article className="metric-card"><h3>Applications</h3><p>{summary.applications}</p></article>
        <article className="metric-card"><h3>Interviews</h3><p>{summary.interviews}</p></article>
        <article className="metric-card"><h3>Offers</h3><p>{summary.offers}</p></article>
        <article className="metric-card"><h3>Earnings</h3><p>${summary.earnings}</p></article>
        <article className="metric-card"><h3>Learning Hours</h3><p>{summary.learning_hours}h</p></article>
        <article className="metric-card"><h3>Streak</h3><p>{summary.streak_days} days</p></article>
      </section>

      <section className="panel">
        <div className="panel-header">
          <h2>Focus Areas</h2>
        </div>
        <div className="chip-row">
          {summary.focus.map((item) => <span key={item} className="chip">{item}</span>)}
        </div>
      </section>

      <section className="panel">
        <div className="panel-header">
          <h2>Recent Activity</h2>
        </div>
        <ul className="activity-list">
          {summary.recent_activity.map((item) => <li key={item.title}>{item.title} <span>{item.time}</span></li>)}
        </ul>
      </section>
    </div>
  );
}

export default DashboardPage;
