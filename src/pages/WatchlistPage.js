// src/pages/WatchlistPage.js
// Bet Performance Watchlist — MTD vs LM vs LY
// Source: Betshop_report_Cameroon_YYYY-MM.xlsx (même fichier que CAMPRESJ)
import React, { useState, useRef, useCallback, useMemo } from 'react';
import * as XLSX from 'xlsx';
import { saveAs } from 'file-saver';

const PAGE = 50;

// ── Metric definitions (colonnes du betshop report) ──────────────────────────
const METRICS = {
  tickets: {
    label: 'Bet Tickets',
    mtd: 'Bet tickets MTD', lm: 'Bet tickets LM', ly: 'Bet tickets LY',
    lmTarget: 'Bet Ticket LM +15%', lyTarget: 'Bet ticket LY +15 %',
  },
  payin: {
    label: 'Payin Bet',
    mtd: 'Payin Bet MTD', lm: 'Payin Bet LM', ly: 'Payin Bet LY',
    lmTarget: 'Payin LM  +15%', lyTarget: 'Payin LY +15 %',
  },
  ggr: {
    label: 'GGR Bet',
    mtd: 'GGR Bet MTD', lm: 'GGR Bet LM', ly: 'GGR Bet LY',
    lmTarget: null, lyTarget: null,
  },
};

function nv(row, col) {
  if (!col) return 0;
  const v = parseFloat(row[col]);
  return isNaN(v) ? 0 : v;
}
function fmt(v) {
  if (v == null) return '—';
  if (Math.abs(v) >= 1000000) return (v/1000000).toFixed(1)+'M';
  if (Math.abs(v) >= 1000)    return (v/1000).toFixed(0)+'K';
  return Math.round(v).toLocaleString('fr-FR');
}
function pct(a, b) {
  if (!b || b === 0) return null;
  return ((a - b) / b) * 100;
}
function pctBadge(p) {
  if (p == null) return <span style={{ color:'var(--muted)', fontSize:11 }}>—</span>;
  const ok = p >= 0;
  return (
    <span style={{
      fontSize:11, padding:'2px 6px', borderRadius:4, fontWeight:600,
      background: ok ? 'var(--deposit-bg)' : 'var(--danger-bg)',
      color: ok ? 'var(--deposit)' : 'var(--danger)',
    }}>{ok?'+':''}{p.toFixed(1)}%</span>
  );
}

// ── Parse betshop XLSX ────────────────────────────────────────────────────────
function parseBetshopXLSX(file) {
  return new Promise((res, rej) => {
    const rd = new FileReader();
    rd.onload = e => {
      try {
        const wb = XLSX.read(e.target.result, { type:'array' });
        // Try to detect country/month from filename
        const fname = file.name;
        const mMatch = fname.match(/(\d{4}[-_]\d{2})/);
        const monthKey = mMatch ? mMatch[1].replace('_','-') : '';
        const cMatch = fname.match(/Betshop[_\s]report[_\s](\w+)/i);
        const country = cMatch ? cMatch[1] : 'Unknown';

        const rows = [];
        wb.SheetNames.forEach(sheet => {
          const data = XLSX.utils.sheet_to_json(wb.Sheets[sheet], { defval: 0 });
          data.forEach(row => {
            const shop = String(row['Shop'] || '').trim();
            const market = String(row['Market'] || '').trim();
            if (!shop) return;
            rows.push({ ...row, _shop: shop, _market: market, _country: country, _month: monthKey });
          });
        });
        res({ rows, country, monthKey, filename: file.name });
      } catch(err) { rej(err); }
    };
    rd.onerror = rej;
    rd.readAsArrayBuffer(file);
  });
}

// ── Aggregate by market ───────────────────────────────────────────────────────
function aggregateByMarket(rows, metric) {
  const def = METRICS[metric];
  const byMarket = {};
  rows.forEach(r => {
    const m = r._market || 'Unknown';
    if (!byMarket[m]) byMarket[m] = {
      name: m, shopCount: 0,
      mtd:0, lm:0, ly:0, lmTarget:0, lyTarget:0,
    };
    const b = byMarket[m];
    b.shopCount += 1;
    b.mtd      += nv(r, def.mtd);
    b.lm       += nv(r, def.lm);
    b.ly       += nv(r, def.ly);
    if (def.lmTarget) b.lmTarget += nv(r, def.lmTarget);
    if (def.lyTarget) b.lyTarget += nv(r, def.lyTarget);
  });
  return Object.values(byMarket);
}

// ── Compute watchlist ─────────────────────────────────────────────────────────
function computeWatchlist(rows, metric) {
  const def = METRICS[metric];
  const hasTarget = !!def.lmTarget;
  return rows.map(r => {
    const mtd = nv(r, def.mtd);
    const lm  = nv(r, def.lm);
    const ly  = nv(r, def.ly);
    const target = hasTarget ? nv(r, def.lmTarget) : 0;
    const severity = hasTarget && target > 0
      ? (mtd / target) - 1          // % vs target (negative = bad)
      : lm > 0 ? (mtd - lm) / lm   // % vs LM
      : 0;
    return { ...r, _mtd:mtd, _lm:lm, _ly:ly, _target:target, _severity:severity };
  }).filter(r => r._severity < 0).sort((a,b) => a._severity - b._severity);
}

// ── Upload slot ───────────────────────────────────────────────────────────────
function UploadSlot({ file, onFile }) {
  const ref = useRef();
  return (
    <div onClick={() => ref.current.click()}
      onDragOver={e => e.preventDefault()}
      onDrop={e => { e.preventDefault(); if (e.dataTransfer.files[0]) onFile(e.dataTransfer.files[0]); }}
      className={`drop-zone ${file ? 'has-file' : ''}`} style={{ cursor:'pointer' }}>
      <input ref={ref} type="file" accept=".xlsx,.xls" hidden
        onChange={e => onFile(e.target.files[0])} />
      <div className="drop-icon">{file ? '✅' : '📊'}</div>
      <div className="drop-label">{file ? 'Loaded — click to replace' : 'Betshop_report_Cameroon_YYYY-MM.xlsx'}</div>
      <div className="drop-sub">Colonnes : Market · Shop · Bet tickets MTD/LM/LY · Payin · GGR · LY+15%</div>
      {file && <div className="file-chip">✓ {file.name}</div>}
    </div>
  );
}

// ── Severity bar ─────────────────────────────────────────────────────────────
function SeverityBar({ value }) {
  // value is negative (worse = more negative)
  const pct = Math.min(Math.abs(value) * 100, 100);
  const color = pct > 50 ? '#E24B4A' : pct > 25 ? '#F59E0B' : '#FBBF24';
  return (
    <div style={{ display:'flex', alignItems:'center', gap:6 }}>
      <div style={{ flex:1, height:4, background:'var(--border)', borderRadius:2, overflow:'hidden' }}>
        <div style={{ width:`${pct}%`, height:'100%', background:color, borderRadius:2 }}/>
      </div>
      <span style={{ fontSize:10, color, fontWeight:600, minWidth:36, textAlign:'right' }}>
        {value >= 0 ? '+' : ''}{(value*100).toFixed(1)}%
      </span>
    </div>
  );
}

// ── Pagination ────────────────────────────────────────────────────────────────
function Pagination({ page, total, totalPages, onPage }) {
  if (totalPages <= 1) return null;
  const start = (page-1)*PAGE+1, end = Math.min(page*PAGE, total);
  const pages = [];
  for (let i=1;i<=totalPages;i++) {
    if (i===1||i===totalPages||Math.abs(i-page)<=2) pages.push(i);
    else if (pages[pages.length-1]!=='…') pages.push('…');
  }
  return (
    <div style={{ display:'flex', alignItems:'center', justifyContent:'space-between',
      padding:'10px 14px', borderTop:'1px solid var(--border)', fontSize:12, color:'var(--muted)' }}>
      <span>{start}–{end} of {total.toLocaleString()}</span>
      <div style={{ display:'flex', gap:3 }}>
        <button className="btn sm" onClick={() => onPage(page-1)} disabled={page===1}>‹</button>
        {pages.map((p,i) => typeof p==='number'
          ? <button key={i} className="btn sm" onClick={() => onPage(p)}
              style={{ background:p===page?'var(--accent)':'', color:p===page?'#fff':'',
                borderColor:p===page?'var(--accent)':'' }}>{p}</button>
          : <span key={i} style={{ padding:'0 4px', lineHeight:'28px' }}>…</span>
        )}
        <button className="btn sm" onClick={() => onPage(page+1)} disabled={page===totalPages}>›</button>
      </div>
    </div>
  );
}

// ── Main Component ────────────────────────────────────────────────────────────
export default function WatchlistPage() {
  const [file,     setFile]     = useState(null);
  const [data,     setData]     = useState(null); // { rows, country, monthKey }
  const [loading,  setLoading]  = useState(false);
  const [metric,   setMetric]   = useState('tickets');
  const [tab,      setTab]      = useState('watchlist'); // 'watchlist'|'shop'|'market'
  const [search,   setSearch]   = useState('');
  const [page,     setPage]     = useState(1);
  const [mktFilter,setMktFilter]= useState('');

  const loadFile = useCallback(async (f) => {
    setLoading(true); setFile(f);
    try {
      const result = await parseBetshopXLSX(f);
      setData(result);
      setPage(1); setSearch('');
      setMktFilter('');
    } catch(e) { console.error(e); }
    setLoading(false);
  }, []);

  const def = METRICS[metric];

  // Filtered rows
  const filtered = useMemo(() => {
    if (!data) return [];
    let rows = data.rows;
    if (mktFilter) rows = rows.filter(r => r._market === mktFilter);
    if (search.trim()) {
      const q = search.toLowerCase();
      rows = rows.filter(r =>
        r._shop.toLowerCase().includes(q) || r._market.toLowerCase().includes(q)
      );
    }
    return rows;
  }, [data, mktFilter, search]);

  const markets = useMemo(() =>
    data ? [...new Set(data.rows.map(r => r._market).filter(Boolean))].sort() : [],
  [data]);

  // Tab data
  const watchlistRows = useMemo(() => computeWatchlist(filtered, metric), [filtered, metric]);
  const shopRows = useMemo(() => {
    return [...filtered].map(r => ({
      ...r,
      _mtd: nv(r, def.mtd), _lm: nv(r, def.lm), _ly: nv(r, def.ly),
      _target: def.lmTarget ? nv(r, def.lmTarget) : 0,
      _lyTarget: def.lyTarget ? nv(r, def.lyTarget) : 0,
    })).sort((a,b) => b._mtd - a._mtd);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [filtered, def]);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const marketRows = useMemo(() => aggregateByMarket(filtered, metric).sort((a,b) => b.mtd - a.mtd), [filtered, metric]);

  const activeRows = tab === 'watchlist' ? watchlistRows : tab === 'shop' ? shopRows : marketRows;
  const totalPages = Math.max(1, Math.ceil(activeRows.length / PAGE));
  const pageRows   = activeRows.slice((page-1)*PAGE, page*PAGE);

  // KPIs
  const kpis = useMemo(() => {
    if (!data || !data.rows.length) return null;
    const rows = filtered;
    return {
      shops:    rows.length,
      mtd:      rows.reduce((s,r) => s+nv(r,def.mtd), 0),
      lm:       rows.reduce((s,r) => s+nv(r,def.lm), 0),
      ly:       rows.reduce((s,r) => s+nv(r,def.ly), 0),
      target:   def.lmTarget ? rows.reduce((s,r) => s+nv(r,def.lmTarget), 0) : 0,
      watchlist: watchlistRows.length,
    };
  }, [data, filtered, def, watchlistRows]); // eslint-disable-line react-hooks/exhaustive-deps

  function exportCSV() {
    if (!activeRows.length) return;
    const wb = XLSX.utils.book_new();
    let rows;
    if (tab === 'watchlist') {
      rows = activeRows.map(r => ({
        Shop: r._shop, Market: r._market,
        MTD: r._mtd, LM: r._lm, LY: r._ly,
        Target: r._target || '',
        'Severity (%)': (r._severity * 100).toFixed(1),
      }));
    } else if (tab === 'shop') {
      rows = activeRows.map(r => ({
        Shop: r._shop, Market: r._market,
        MTD: r._mtd, LM: r._lm, 'vs LM (%)': pct(r._mtd,r._lm)?.toFixed(1)||'',
        LY: r._ly, 'vs LY (%)': pct(r._mtd,r._ly)?.toFixed(1)||'',
        Target: r._target||'',
      }));
    } else {
      rows = activeRows.map(r => ({
        Market: r.name, Shops: r.shopCount,
        MTD: Math.round(r.mtd), LM: Math.round(r.lm),
        'vs LM (%)': pct(r.mtd,r.lm)?.toFixed(1)||'',
        LY: Math.round(r.ly), 'vs LY (%)': pct(r.mtd,r.ly)?.toFixed(1)||'',
      }));
    }
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), tab);
    const blob = new Blob([XLSX.write(wb,{bookType:'xlsx',type:'array'})],
      {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
    saveAs(blob, `Watchlist_${metric}_${data?.country}_${data?.monthKey}.xlsx`);
  }

  // ── Render ────────────────────────────────────────────────────────────────
  if (!data) {
    return (
      <div>
        <p className="section-label">Upload Betshop Report</p>
        <div style={{ fontSize:13, color:'var(--muted)', marginBottom:'1rem' }}>
          Même fichier que CAMPRESJ — analyse MTD vs LM vs LY, classement des shops en retard.
        </div>
        <UploadSlot file={file} onFile={loadFile}/>
        {loading && <p style={{ color:'var(--muted)', fontSize:13, marginTop:12 }}>⟳ Analyse...</p>}
      </div>
    );
  }

  return (
    <div>
      {/* ── Header ── */}
      <div style={{ display:'flex', gap:10, alignItems:'center', marginBottom:16, flexWrap:'wrap' }}>
        <div style={{ fontSize:13, color:'var(--muted)' }}>
          📊 {data.country} — {data.monthKey} — {data.filename}
        </div>
        <div style={{ flex:1 }}/>
        {/* Metric selector */}
        <div style={{ display:'flex', gap:4 }}>
          {Object.entries(METRICS).map(([k, m]) => (
            <button key={k} onClick={() => { setMetric(k); setPage(1); }} style={{
              fontSize:11, padding:'5px 12px', borderRadius:6, border:'none',
              cursor:'pointer', fontWeight:600,
              background: metric===k ? 'var(--accent)' : 'var(--bg3)',
              color: metric===k ? '#fff' : 'var(--muted)',
            }}>{m.label}</button>
          ))}
        </div>
        <button className="btn sm" onClick={() => { setData(null); setFile(null); }}>↩ Nouveau</button>
        <button className="btn sm" onClick={exportCSV}>⬇ Export</button>
      </div>

      {/* ── KPIs ── */}
      {kpis && (
        <div style={{ display:'flex', gap:10, marginBottom:16, flexWrap:'wrap' }}>
          {[
            { label:'Shops analysés',  value:kpis.shops,      color:'var(--text)' },
            { label:'MTD',             value:fmt(kpis.mtd),   color:'#60A5FA' },
            { label:'vs LM',           value:kpis.lm > 0 ? `${pct(kpis.mtd,kpis.lm)?.toFixed(1)}%` : '—',
              color: (pct(kpis.mtd,kpis.lm)||0) >= 0 ? 'var(--deposit)' : 'var(--danger)' },
            { label:'vs LY',           value:kpis.ly > 0 ? `${pct(kpis.mtd,kpis.ly)?.toFixed(1)}%` : '—',
              color: (pct(kpis.mtd,kpis.ly)||0) >= 0 ? 'var(--deposit)' : 'var(--danger)' },
            { label:'⚠️ Needs attention', value:kpis.watchlist, color:'#F59E0B',
              sub:`${((kpis.watchlist/kpis.shops)*100).toFixed(0)}% des shops` },
          ].map((k,i) => (
            <div key={i} style={{ background:'var(--bg2)', border:'1px solid var(--border)',
              borderRadius:10, padding:'12px 16px', flex:1, minWidth:100 }}>
              <div style={{ fontSize:20, fontWeight:700, color:k.color }}>{k.value}</div>
              <div style={{ fontSize:10, color:'var(--muted)', marginTop:3, fontWeight:600,
                letterSpacing:'.05em', textTransform:'uppercase' }}>{k.label}</div>
              {k.sub && <div style={{ fontSize:10, color:'var(--muted)', marginTop:2 }}>{k.sub}</div>}
            </div>
          ))}
        </div>
      )}

      {/* ── Filters ── */}
      <div style={{ display:'flex', gap:8, marginBottom:10, flexWrap:'wrap', alignItems:'center' }}>
        <select value={mktFilter} onChange={e => { setMktFilter(e.target.value); setPage(1); }}
          className="field-input" style={{ minWidth:150, fontSize:12 }}>
          <option value="">Tous les marchés</option>
          {markets.map(m => <option key={m} value={m}>{m}</option>)}
        </select>
        <input value={search} onChange={e => { setSearch(e.target.value); setPage(1); }}
          placeholder="Rechercher shop / marché..." className="field-input" style={{ flex:1, fontSize:12 }}/>
        <span style={{ fontSize:12, color:'var(--muted)', whiteSpace:'nowrap' }}>
          {filtered.length} shops
        </span>
      </div>

      {/* ── Tabs ── */}
      <div style={{ display:'flex', gap:6, marginBottom:12 }}>
        {[
          { k:'watchlist', label:`⚠️ Needs Attention (${watchlistRows.length})`, color:'#F59E0B', bg:'rgba(245,158,11,0.1)' },
          { k:'shop',      label:`🏪 Par Shop (${shopRows.length})`,             color:'var(--accent)', bg:'var(--accent-dim)' },
          { k:'market',    label:`🗺️ Par Marché (${marketRows.length})`,         color:'#A78BFA', bg:'rgba(167,139,250,0.1)' },
        ].map(t => (
          <button key={t.k} onClick={() => { setTab(t.k); setPage(1); }} style={{
            fontSize:12, padding:'7px 14px', borderRadius:7, border:'none',
            cursor:'pointer', fontWeight:600,
            background: tab===t.k ? t.bg : 'var(--bg3)',
            color: tab===t.k ? t.color : 'var(--muted)',
            boxShadow: tab===t.k ? `0 0 0 1px ${t.color}` : 'none',
          }}>{t.label}</button>
        ))}
      </div>

      {/* ── Table ── */}
      <div style={{ background:'var(--bg2)', border:'1px solid var(--border)', borderRadius:10, overflow:'hidden' }}>
        <div style={{ overflowX:'auto', overflowY:'auto', maxHeight:520 }}>
          <table style={{ width:'100%', borderCollapse:'collapse', fontSize:12 }}>
            <thead>
              <tr style={{ borderBottom:'1px solid var(--border)' }}>
                {tab === 'watchlist' && <>
                  <th style={{ padding:'8px 10px', textAlign:'left', color:'var(--muted)', fontWeight:500 }}>Shop</th>
                  <th style={{ padding:'8px 10px', textAlign:'left', color:'var(--muted)', fontWeight:500 }}>Marché</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>MTD</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>LM</th>
                  {def.lmTarget && <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>Objectif LM+15%</th>}
                  <th style={{ padding:'8px 10px', color:'var(--muted)', fontWeight:500, minWidth:140 }}>Retard</th>
                </>}
                {tab === 'shop' && <>
                  <th style={{ padding:'8px 10px', textAlign:'left', color:'var(--muted)', fontWeight:500 }}>Shop</th>
                  <th style={{ padding:'8px 10px', textAlign:'left', color:'var(--muted)', fontWeight:500 }}>Marché</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>MTD</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>LM</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>vs LM</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>LY</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>vs LY</th>
                  {def.lyTarget && <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>LY+15%</th>}
                </>}
                {tab === 'market' && <>
                  <th style={{ padding:'8px 10px', textAlign:'left', color:'var(--muted)', fontWeight:500 }}>Marché</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>Shops</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>MTD</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>LM</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>vs LM</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>LY</th>
                  <th style={{ padding:'8px 10px', textAlign:'right', color:'var(--muted)', fontWeight:500 }}>vs LY</th>
                </>}
              </tr>
            </thead>
            <tbody>
              {pageRows.length === 0 && (
                <tr><td colSpan={8} style={{ padding:'3rem', textAlign:'center', color:'var(--muted)' }}>
                  {tab==='watchlist' ? '✅ Tous les shops atteignent leur objectif !' : 'Aucune donnée'}
                </td></tr>
              )}
              {pageRows.map((r, i) => {
                const rowBg = i%2===0?'transparent':'rgba(255,255,255,.02)';
                if (tab === 'watchlist') return (
                  <tr key={i} style={{ borderBottom:'0.5px solid var(--border)', background:rowBg }}>
                    <td style={{ padding:'6px 10px', fontWeight:600, fontSize:11, fontFamily:'monospace' }}>{r._shop}</td>
                    <td style={{ padding:'6px 10px', fontSize:11, color:'var(--muted)' }}>{r._market}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right', color:'#60A5FA', fontWeight:600 }}>{fmt(r._mtd)}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right', color:'var(--muted)' }}>{fmt(r._lm)}</td>
                    {def.lmTarget && <td style={{ padding:'6px 10px', textAlign:'right', color:'var(--muted)' }}>{fmt(r._target)}</td>}
                    <td style={{ padding:'6px 10px', minWidth:140 }}><SeverityBar value={r._severity}/></td>
                  </tr>
                );
                if (tab === 'shop') return (
                  <tr key={i} style={{ borderBottom:'0.5px solid var(--border)', background:rowBg }}>
                    <td style={{ padding:'6px 10px', fontWeight:600, fontSize:11, fontFamily:'monospace' }}>{r._shop}</td>
                    <td style={{ padding:'6px 10px', fontSize:11, color:'var(--muted)' }}>{r._market}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right', fontWeight:600, color:'#60A5FA' }}>{fmt(r._mtd)}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right', color:'var(--muted)' }}>{fmt(r._lm)}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right' }}>{pctBadge(pct(r._mtd,r._lm))}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right', color:'var(--muted)' }}>{fmt(r._ly)}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right' }}>{pctBadge(pct(r._mtd,r._ly))}</td>
                    {def.lyTarget && <td style={{ padding:'6px 10px', textAlign:'right', color:'var(--muted)', fontSize:11 }}>{fmt(r._lyTarget)}</td>}
                  </tr>
                );
                if (tab === 'market') return (
                  <tr key={i} style={{ borderBottom:'0.5px solid var(--border)', background:rowBg }}>
                    <td style={{ padding:'6px 10px', fontWeight:600 }}>{r.name}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right', color:'var(--muted)' }}>{r.shopCount}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right', fontWeight:600, color:'#60A5FA' }}>{fmt(r.mtd)}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right', color:'var(--muted)' }}>{fmt(r.lm)}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right' }}>{pctBadge(pct(r.mtd,r.lm))}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right', color:'var(--muted)' }}>{fmt(r.ly)}</td>
                    <td style={{ padding:'6px 10px', textAlign:'right' }}>{pctBadge(pct(r.mtd,r.ly))}</td>
                  </tr>
                );
                return null;
              })}
            </tbody>
          </table>
        </div>
        <Pagination page={page} total={activeRows.length} totalPages={totalPages} onPage={setPage}/>
      </div>
    </div>
  );
}
