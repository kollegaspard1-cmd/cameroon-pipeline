// src/pages/HistoryPage.js
import React, { useEffect, useState, useMemo } from 'react';
import { loadRuns } from '../lib/runHistory';

// ── Sparkline SVG ────────────────────────────────────────────────────────────
function Sparkline({ data, color, width=60, height=24 }) {
  if (!data || data.length < 2) return null;
  const min = Math.min(...data), max = Math.max(...data);
  const range = max - min || 1;
  const pts = data.map((v, i) => {
    const x = (i / (data.length - 1)) * width;
    const y = height - ((v - min) / range) * height;
    return `${x},${y}`;
  }).join(' ');
  return (
    <svg width={width} height={height} style={{ display:'block' }}>
      <polyline points={pts} fill="none" stroke={color} strokeWidth="1.5"
        strokeLinecap="round" strokeLinejoin="round"/>
    </svg>
  );
}

// ── Multi-line chart SVG ─────────────────────────────────────────────────────
function LineChart({ runs, metric, color, label }) {
  const W = 100, H = 52;
  const data = [...runs].reverse().map(r => r.stats?.[metric] ?? 0);
  if (data.length < 2) return null;
  const min = 0, max = Math.max(...data, 1);
  const pts = data.map((v, i) => {
    const x = (i / (data.length - 1)) * W;
    const y = H - ((v - min) / (max - min)) * H;
    return `${x.toFixed(1)},${y.toFixed(1)}`;
  }).join(' ');
  return (
    <div style={{ flex:1, minWidth:0 }}>
      <div style={{ fontSize:10, color:'var(--muted)', marginBottom:4, fontWeight:600, letterSpacing:'.05em' }}>
        {label}
      </div>
      <svg viewBox={`0 0 ${W} ${H}`} style={{ width:'100%', height:52, display:'block', overflow:'visible' }}>
        <polyline points={pts} fill="none" stroke={color} strokeWidth="2"
          strokeLinecap="round" strokeLinejoin="round"/>
        {data.map((v, i) => {
          const x = (i / (data.length - 1)) * W;
          const y = H - ((v - min) / (max - min)) * H;
          return <circle key={i} cx={x.toFixed(1)} cy={y.toFixed(1)} r="2" fill={color}/>;
        })}
      </svg>
      <div style={{ display:'flex', justifyContent:'space-between', fontSize:9, color:'var(--muted)', marginTop:2 }}>
        <span>{data[0]}</span>
        <span style={{ color, fontWeight:700 }}>{data[data.length-1]}</span>
      </div>
    </div>
  );
}

// ── Big chart (players 30 days) ───────────────────────────────────────────────
function BigChart({ runs }) {
  const W = 800, H = 160, PAD = { top:16, right:16, bottom:32, left:44 };
  const iW = W - PAD.left - PAD.right;
  const iH = H - PAD.top - PAD.bottom;

  // Take last 30 runs, oldest first
  const data = [...runs].reverse().slice(0, 30);
  const [hoveredSeries, setHoveredSeries] = useState(null);

  if (data.length < 2) return null;

  const series = [
    { key:'totalPlayers',              label:'Players',      color:'#60A5FA' },
    { key:'byCampaign.sportBonus',     label:'Sport bonus',  color:'#34D399' },
    { key:'byCampaign.casinoBonus',    label:'Casino bonus', color:'#A78BFA' },
    { key:'byCampaign.cashback',       label:'Cashback',     color:'#FBBF24' },
  ];

  function getVal(run, key) {
    if (key.includes('.')) {
      const [a,b] = key.split('.');
      return run.stats?.[a]?.[b] ?? 0;
    }
    return run.stats?.[key] ?? 0;
  }

  const allVals = series.flatMap(s => data.map(r => getVal(r, s.key)));
  const maxVal = Math.max(...allVals, 1);

  function toX(i) { return PAD.left + (i / (data.length - 1)) * iW; }
  function toY(v) { return PAD.top + iH - (v / maxVal) * iH; }

  // Y grid lines
  const gridY = [0, 0.25, 0.5, 0.75, 1].map(p => ({
    y: PAD.top + iH - p * iH,
    label: Math.round(p * maxVal).toLocaleString(),
  }));

  // X labels (every ~5 runs)
  const xLabels = data
    .map((r, i) => ({ i, label: fmtDateShort(r.createdAt) }))
    .filter((_, i) => i % Math.max(1, Math.floor(data.length / 6)) === 0 || i === data.length - 1);

  function fmtDateShort(ts) {
    if (!ts) return '';
    const d = ts.toDate?.() ?? new Date(ts);
    return `${d.getDate()}/${d.getMonth()+1}`;
  }


  return (
    <div style={{ background:'var(--bg2)', border:'1px solid var(--border)', borderRadius:10, padding:'16px', marginBottom:20 }}>
      <div style={{ display:'flex', alignItems:'center', justifyContent:'space-between', marginBottom:12 }}>
        <div style={{ fontSize:13, fontWeight:700, color:'var(--text)' }}>
          📈 Évolution sur 30 jours
        </div>
        <div style={{ display:'flex', gap:12 }}>
          {series.map(s => (
            <div key={s.key}
              onMouseEnter={() => setHoveredSeries(s.key)}
              onMouseLeave={() => setHoveredSeries(null)}
              style={{ display:'flex', alignItems:'center', gap:5, cursor:'default',
                opacity: hoveredSeries && hoveredSeries !== s.key ? 0.3 : 1,
                transition:'opacity .15s' }}>
              <div style={{ width:10, height:3, borderRadius:2, background:s.color }}/>
              <span style={{ fontSize:11, color:'var(--muted)' }}>{s.label}</span>
            </div>
          ))}
        </div>
      </div>

      <svg viewBox={`0 0 ${W} ${H}`} style={{ width:'100%', height:'auto', display:'block', overflow:'visible' }}>
        {/* Grid */}
        {gridY.map((g, i) => (
          <g key={i}>
            <line x1={PAD.left} y1={g.y} x2={W - PAD.right} y2={g.y}
              stroke="var(--border)" strokeWidth="0.5" strokeDasharray="3 3"/>
            <text x={PAD.left - 6} y={g.y + 4} textAnchor="end"
              fontSize="9" fill="var(--muted)">{g.label}</text>
          </g>
        ))}

        {/* X labels */}
        {xLabels.map(({ i, label }) => (
          <text key={i} x={toX(i)} y={H - 4} textAnchor="middle"
            fontSize="9" fill="var(--muted)">{label}</text>
        ))}

        {/* Series lines */}
        {series.map(s => {
          const pts = data.map((r, i) => `${toX(i).toFixed(1)},${toY(getVal(r, s.key)).toFixed(1)}`).join(' ');
          const opacity = hoveredSeries ? (hoveredSeries === s.key ? 1 : 0.15) : 0.85;
          return (
            <g key={s.key} style={{ transition:'opacity .15s', opacity }}>
              <polyline points={pts} fill="none" stroke={s.color} strokeWidth="2"
                strokeLinecap="round" strokeLinejoin="round"/>
              {data.map((r, i) => (
                <circle key={i} cx={toX(i).toFixed(1)} cy={toY(getVal(r, s.key)).toFixed(1)}
                  r="2.5" fill={s.color}/>
              ))}
            </g>
          );
        })}
      </svg>
    </div>
  );
}

// ── Main component ────────────────────────────────────────────────────────────
export default function HistoryPage() {
  const [runs,    setRuns]    = useState([]);
  const [loading, setLoading] = useState(true);
  const [error,   setError]   = useState('');

  useEffect(() => {
    loadRuns(30)
      .then(setRuns)
      .catch(err => setError(err.message))
      .finally(() => setLoading(false));
  }, []);

  // Mini sparklines data (last 10 runs per metric)
  const sparkData = useMemo(() => {
    const rev = [...runs].reverse().slice(0, 10);
    return {
      players:  rev.map(r => r.stats?.totalPlayers ?? 0),
      sport:    rev.map(r => r.stats?.byCampaign?.sportBonus ?? 0),
      casino:   rev.map(r => r.stats?.byCampaign?.casinoBonus ?? 0),
      cashback: rev.map(r => r.stats?.byCampaign?.cashback ?? 0),
      spribe:   rev.map(r => r.stats?.byCampaign?.spribe ?? 0),
    };
  }, [runs]);

  if (loading) return <p style={{ color:'var(--muted)', fontSize:14 }}>Loading history from Firebase…</p>;

  if (error) return (
    <div style={{ padding:'12px 16px', background:'rgba(255,77,77,0.1)',
      border:'1px solid var(--danger)', borderRadius:8,
      color:'var(--danger)', fontSize:13 }}>
      <b>Firebase error:</b> {error}
    </div>
  );

  if (runs.length === 0) return (
    <p style={{ color:'var(--muted)', fontSize:14 }}>
      No runs yet. Check "Save to Firebase" when running the pipeline.
    </p>
  );

  function fmtDate(ts) {
    if (!ts) return '—';
    const d = ts.toDate?.() ?? new Date(ts);
    return d.toLocaleString('fr-FR', { day:'2-digit', month:'2-digit', year:'numeric',
      hour:'2-digit', minute:'2-digit' });
  }

  return (
    <div>

      {/* ── KPI mini cards avec sparklines ── */}
      <div style={{ display:'grid', gridTemplateColumns:'repeat(5,1fr)', gap:10, marginBottom:20 }}>
        {[
          { label:'Players',      data:sparkData.players,  color:'#60A5FA', val:runs[0]?.stats?.totalPlayers },
          { label:'Sport bonus',  data:sparkData.sport,    color:'#34D399', val:runs[0]?.stats?.byCampaign?.sportBonus },
          { label:'Casino bonus', data:sparkData.casino,   color:'#A78BFA', val:runs[0]?.stats?.byCampaign?.casinoBonus },
          { label:'Cashback',     data:sparkData.cashback, color:'#FBBF24', val:runs[0]?.stats?.byCampaign?.cashback },
          { label:'Spribe',       data:sparkData.spribe,   color:'#F87171', val:runs[0]?.stats?.byCampaign?.spribe },
        ].map(k => (
          <div key={k.label} style={{
            background:'var(--bg2)', border:'1px solid var(--border)',
            borderRadius:10, padding:'12px 14px',
          }}>
            <div style={{ display:'flex', justifyContent:'space-between', alignItems:'flex-start', marginBottom:8 }}>
              <div>
                <div style={{ fontSize:20, fontWeight:700, color:k.color }}>
                  {(k.val ?? 0).toLocaleString()}
                </div>
                <div style={{ fontSize:10, color:'var(--muted)', marginTop:2, fontWeight:600, letterSpacing:'.05em' }}>
                  {k.label.toUpperCase()}
                </div>
              </div>
              <Sparkline data={k.data} color={k.color} width={56} height={28}/>
            </div>
          </div>
        ))}
      </div>

      {/* ── Big chart ── */}
      {runs.length >= 2 && <BigChart runs={runs} />}

      {/* ── Tableau historique ── */}
      <p className="section-label" style={{ marginBottom:10 }}>
        Runs ({runs.length})
      </p>
      <div className="card" style={{ padding:0, overflow:'hidden' }}>
        <div style={{ overflowX:'auto', WebkitOverflowScrolling:'touch' }}>
          <table className="hist-table" style={{ minWidth:700 }}>
            <thead>
              <tr>
                <th>Date</th>
                <th>Fichiers</th>
                <th>Players</th>
                <th>Phones</th>
                <th>Casino</th>
                <th>Sport</th>
                <th>Cashback</th>
                <th>Spribe</th>
                <th>Files</th>
              </tr>
            </thead>
            <tbody>
              {runs.map(run => {
                const s = run.stats || {};
                const bc = s.byCampaign || {};
                return (
                  <tr key={run.id}>
                    <td style={{ whiteSpace:'nowrap', color:'var(--muted)', fontSize:12 }}>
                      {fmtDate(run.createdAt)}
                    </td>
                    <td style={{ fontSize:12 }}>
                      <div>{run.fileNames?.excel ?? '—'}</div>
                      <div style={{ color:'var(--muted)' }}>{run.fileNames?.csv ?? ''}</div>
                    </td>
                    <td><b style={{ color:'var(--accent)' }}>{s.totalPlayers?.toLocaleString() ?? '—'}</b></td>
                    <td>{s.phonesExtracted ?? '—'}</td>
                    <td style={{ color:'#A78BFA' }}>{bc.casinoBonus ?? '—'}</td>
                    <td style={{ color:'#34D399' }}>{bc.sportBonus ?? '—'}</td>
                    <td style={{ color:'#FBBF24' }}>{bc.cashback ?? '—'}</td>
                    <td style={{ color:'#F87171' }}>{bc.spribe ?? '—'}</td>
                    <td>
                      <span className="tag green">{run.outputCount ?? '—'} files</span>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
