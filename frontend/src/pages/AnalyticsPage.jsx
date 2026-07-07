import { useEffect, useState } from 'react';

function AnalyticsPage() {
  const [analytics, setAnalytics] = useState(null);

  useEffect(() => {
    fetch('http://127.0.0.1:8000/api/analytics', { headers: { Authorization: 'Basic ' + btoa('aiuser:aimissioncontrol') } })
      .then((res) => res.json())
      .then((data) => setAnalytics(data));
  }, []);

  if (!analytics) return <div className="panel">Loading analytics...</div>;

  return (
    <div>
      <header className="hero compact">
        <div>
          <p className="eyebrow">Analytics</p>
          <h1>Conversion insights and momentum trends.</h1>
          <p className="subtitle">A polished analytics surface that mirrors your workbook metrics and helps you act faster.</p>
        </div>
      </header>

      <section className="stats-grid">
        {analytics.funnel.map((value, index) => (
          <article className="metric-card" key={analytics.labels[index]}>
            <h3>{analytics.labels[index]}</h3>
            <p>{value}</p>
          </article>
        ))}
      </section>

      <section className="panel">
        <div className="panel-header">
          <h2>Growth Trend</h2>
        </div>
        <div className="bar-chart">
          {analytics.monthly.map((value, index) => (
            <div key={analytics.months[index]} className="bar-row">
              <span>{analytics.months[index]}</span>
              <div className="bar-track"><div className="bar-fill" style={{ height: `${value * 6}px` }} /></div>
            </div>
          ))}
        </div>
      </section>
    </div>
  );
}

export default AnalyticsPage;
