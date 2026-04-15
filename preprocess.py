"""
preprocess.py — reads ev_pressure_data.xlsx, generates a self-contained index.html
with all data embedded as JSON. Mirrors the pattern of the original Pressure Point.

Run: python3 preprocess.py
"""
import json
import re
import base64
from pathlib import Path

try:
    import openpyxl
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl", "-q"])
    import openpyxl

XLSX_PATH = Path(__file__).parent / "ev_pressure_data.xlsx"
OUT_HTML = Path(__file__).parent / "index.html"
LOGO_PATH = Path(__file__).parent / "logo-white.png"

COHORT_ORDER = ["IOU Large", "IOU Mid", "IOU Small", "Muni Large", "Muni Mid", "Muni Small"]

COHORT_DISPLAY = {
    'IOU Large': 'Major Investor-Owned Utilities',
    'IOU Mid':   'Regional Investor-Owned Utilities',
    'IOU Small': 'Local Investor-Owned Utilities',
    'Muni Large': 'Major Public Power Districts',
    'Muni Mid':   'Regional Public Power Districts',
    'Muni Small': 'Community-Owned Utilities',
}


def load_data():
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        rows.append(dict(zip(headers, row)))
    return rows


def group_by_cohort(rows):
    by_cohort = {c: [] for c in COHORT_ORDER}
    for r in rows:
        by_cohort.setdefault(r['Cohort'], []).append(r)
    for items in by_cohort.values():
        items.sort(key=lambda x: x.get('Cohort_Rank') or 999)
    return by_cohort


def embed_logo():
    if not LOGO_PATH.exists():
        return ""
    with open(LOGO_PATH, "rb") as f:
        return base64.b64encode(f.read()).decode('ascii')


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>EV Pressure Point | BlastPoint</title>
<meta name="description" content="The tax credit is gone. The EVs aren't. Find your utility's pressure point.">
<meta property="og:title" content="EV Pressure Point | BlastPoint">
<meta property="og:description" content="New EV sales dropped 35% after the federal tax credit ended. Used EV sales jumped 12%. See your utility's EV pressure profile.">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Figtree:wght@400;500;600;700;800&family=Raleway:wght@600;700;800&display=swap" rel="stylesheet">
<style>
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: 'Figtree', -apple-system, BlinkMacSystemFont, sans-serif;
    background: linear-gradient(180deg, #0f172a 0%, #1e293b 100%);
    color: #f1f5f9;
    min-height: 100vh;
  }
  .hero {
    background: linear-gradient(135deg, #f59e0b 0%, #d97706 50%, #ea580c 100%);
    padding: 60px 20px 80px;
    text-align: center;
    position: relative;
    overflow: hidden;
  }
  .hero::before {
    content: "⚡";
    position: absolute;
    font-size: 300px;
    opacity: 0.08;
    top: -60px;
    right: -40px;
  }
  .hero-inner { max-width: 1100px; margin: 0 auto; position: relative; z-index: 2; }
  .logo { height: 40px; margin-bottom: 30px; }
  .hero h1 {
    font-family: 'Raleway', sans-serif;
    font-size: clamp(2rem, 5vw, 3.75rem);
    font-weight: 800;
    color: white;
    margin: 0 0 16px;
    letter-spacing: -0.02em;
    text-shadow: 0 2px 20px rgba(0,0,0,0.2);
  }
  .hero p.tagline {
    font-size: clamp(1.1rem, 2vw, 1.4rem);
    color: rgba(255,255,255,0.95);
    margin: 0 0 12px;
    font-weight: 500;
  }
  .hero .headline-quote {
    display: inline-block;
    background: rgba(0,0,0,0.25);
    padding: 12px 24px;
    border-radius: 8px;
    font-size: 0.95rem;
    font-style: italic;
    margin-top: 18px;
    max-width: 750px;
    line-height: 1.5;
  }
  .container { max-width: 1200px; margin: 0 auto; padding: 0 20px; }
  .stats-bar {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
    gap: 16px;
    margin: -40px auto 40px;
    max-width: 1100px;
    padding: 0 20px;
    position: relative;
    z-index: 3;
  }
  .stat-card {
    background: white;
    color: #1e293b;
    border-radius: 12px;
    padding: 20px;
    box-shadow: 0 10px 40px rgba(0,0,0,0.15);
  }
  .stat-value { font-size: 2rem; font-weight: 800; color: #ea580c; line-height: 1; }
  .stat-label { font-size: 0.85rem; color: #64748b; margin-top: 6px; }
  .tabs {
    display: flex;
    gap: 8px;
    margin: 0 auto 20px;
    max-width: 1100px;
    overflow-x: auto;
    padding: 0 20px;
  }
  .tab {
    background: rgba(255,255,255,0.1);
    color: white;
    border: 1px solid rgba(255,255,255,0.2);
    padding: 10px 20px;
    border-radius: 8px;
    cursor: pointer;
    white-space: nowrap;
    font-weight: 600;
    transition: all 0.2s;
  }
  .tab:hover { background: rgba(255,255,255,0.15); }
  .tab.active {
    background: #f59e0b;
    color: white;
    border-color: #f59e0b;
    box-shadow: 0 4px 12px rgba(245,158,11,0.3);
  }
  .subtabs {
    display: flex;
    gap: 6px;
    margin: 0 auto 24px;
    max-width: 1100px;
    padding: 0 20px;
  }
  .subtab {
    background: transparent;
    color: rgba(255,255,255,0.7);
    border: 1px solid rgba(255,255,255,0.15);
    padding: 8px 16px;
    border-radius: 6px;
    cursor: pointer;
    font-size: 0.9rem;
    font-weight: 500;
  }
  .subtab.active { background: rgba(245,158,11,0.2); color: white; border-color: #f59e0b; }
  .search {
    max-width: 1100px;
    margin: 0 auto 24px;
    padding: 0 20px;
  }
  .search input {
    width: 100%;
    padding: 14px 18px;
    border-radius: 10px;
    border: 1px solid rgba(255,255,255,0.2);
    background: rgba(15,23,42,0.5);
    color: white;
    font-size: 1rem;
    font-family: inherit;
  }
  .search input::placeholder { color: rgba(255,255,255,0.4); }
  .cohort-title {
    max-width: 1100px;
    margin: 32px auto 16px;
    padding: 0 20px;
    font-family: 'Raleway', sans-serif;
    font-size: 1.5rem;
    font-weight: 700;
    color: white;
  }
  .cohort-subtitle {
    max-width: 1100px;
    margin: 0 auto 20px;
    padding: 0 20px;
    color: rgba(255,255,255,0.6);
    font-size: 0.9rem;
  }
  .ranking-list {
    max-width: 1100px;
    margin: 0 auto;
    padding: 0 20px 80px;
  }
  .rank-row {
    background: rgba(255,255,255,0.05);
    border: 1px solid rgba(255,255,255,0.1);
    border-radius: 12px;
    padding: 16px 20px;
    margin-bottom: 10px;
    display: grid;
    grid-template-columns: 60px 1fr auto auto;
    gap: 20px;
    align-items: center;
    transition: all 0.2s;
    cursor: pointer;
  }
  .rank-row:hover {
    background: rgba(245,158,11,0.1);
    border-color: rgba(245,158,11,0.4);
    transform: translateX(4px);
  }
  .rank-num {
    font-size: 1.5rem;
    font-weight: 800;
    color: #f59e0b;
    text-align: center;
  }
  .rank-num.top3 { color: #fbbf24; font-size: 1.8rem; }
  .rank-utility-name {
    font-weight: 600;
    color: white;
    font-size: 1.05rem;
  }
  .rank-utility-meta {
    font-size: 0.85rem;
    color: rgba(255,255,255,0.5);
    margin-top: 4px;
  }
  .rank-pressure {
    text-align: right;
  }
  .rank-pressure-val {
    font-size: 1.3rem;
    font-weight: 700;
    color: #ef4444;
    line-height: 1;
  }
  .rank-pressure-label {
    font-size: 0.75rem;
    color: rgba(255,255,255,0.5);
    margin-top: 4px;
  }
  .rank-readiness-val {
    font-size: 1.3rem;
    font-weight: 700;
    color: #10b981;
    line-height: 1;
  }
  .rank-readiness-val.low { color: #f59e0b; }
  .rank-readiness-val.verylow { color: #ef4444; }
  .rank-provoke {
    grid-column: 2 / -1;
    background: rgba(245,158,11,0.08);
    border-left: 3px solid #f59e0b;
    padding: 12px 16px;
    margin-top: 14px;
    border-radius: 6px;
    font-size: 0.9rem;
    color: rgba(255,255,255,0.85);
    display: none;
    line-height: 1.5;
  }
  .rank-row.expanded .rank-provoke { display: block; }
  .rank-row.expanded { background: rgba(245,158,11,0.12); border-color: #f59e0b; }
  .provoke-metrics {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 12px;
    margin-top: 12px;
  }
  .metric-pill {
    background: rgba(255,255,255,0.08);
    padding: 10px;
    border-radius: 6px;
    text-align: center;
  }
  .metric-pill-val {
    font-weight: 700;
    color: #f59e0b;
    font-size: 1.05rem;
  }
  .metric-pill-label {
    font-size: 0.72rem;
    color: rgba(255,255,255,0.5);
    margin-top: 2px;
  }
  .programs-row {
    display: flex;
    gap: 8px;
    margin-top: 12px;
    flex-wrap: wrap;
  }
  .program-badge {
    padding: 4px 10px;
    border-radius: 4px;
    font-size: 0.75rem;
    font-weight: 600;
  }
  .program-badge.yes { background: rgba(16,185,129,0.2); color: #10b981; border: 1px solid rgba(16,185,129,0.4); }
  .program-badge.no { background: rgba(239,68,68,0.15); color: #ef4444; border: 1px solid rgba(239,68,68,0.3); }
  .cta-banner {
    background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%);
    border: 1px solid #f59e0b;
    border-radius: 12px;
    padding: 30px;
    text-align: center;
    max-width: 1100px;
    margin: 40px auto;
  }
  .cta-banner h2 {
    color: #f59e0b;
    margin-top: 0;
  }
  .cta-banner a {
    display: inline-block;
    background: #f59e0b;
    color: #0f172a;
    padding: 12px 30px;
    border-radius: 8px;
    text-decoration: none;
    font-weight: 700;
    margin-top: 12px;
  }
  footer {
    text-align: center;
    padding: 30px;
    color: rgba(255,255,255,0.4);
    font-size: 0.85rem;
  }
  footer a { color: #f59e0b; text-decoration: none; }
  @media (max-width: 640px) {
    .rank-row { grid-template-columns: 40px 1fr auto; gap: 12px; padding: 12px 14px; }
    .rank-readiness { display: none; }
  }
</style>
</head>
<body>

<div class="hero">
  <div class="hero-inner">
    <img src="data:image/png;base64,__LOGO_BASE64__" alt="BlastPoint" class="logo">
    <h1>EV Pressure Point</h1>
    <p class="tagline">The tax credit is gone. The EVs aren't. Find your utility's pressure point.</p>
    <div class="headline-quote">
      "Electric-vehicle sales plunged after president ended $7,500 tax credit, but high gas prices just helped drive 12% jump in used-EV sales"
    </div>
  </div>
</div>

<div class="stats-bar">
  <div class="stat-card">
    <div class="stat-value">-35%</div>
    <div class="stat-label">Avg drop in new EV sales post tax credit (Sept 2025)</div>
  </div>
  <div class="stat-card">
    <div class="stat-value">+12%</div>
    <div class="stat-label">Jump in used EV sales (high gas prices)</div>
  </div>
  <div class="stat-card">
    <div class="stat-value">__UTILITY_COUNT__</div>
    <div class="stat-label">Utilities scored on EV readiness</div>
  </div>
  <div class="stat-card">
    <div class="stat-value">__AVG_READINESS__</div>
    <div class="stat-label">Avg EV Readiness Score (0-100)</div>
  </div>
</div>

<div class="tabs" id="tabs">
  <button class="tab active" data-type="IOU">Investor-Owned Utilities</button>
  <button class="tab" data-type="Muni">Municipal Utilities</button>
</div>

<div class="subtabs" id="subtabs">
  <button class="subtab active" data-size="Large">Large</button>
  <button class="subtab" data-size="Mid">Mid</button>
  <button class="subtab" data-size="Small">Small</button>
</div>

<div class="search">
  <input type="text" id="search-input" placeholder="Search for your utility...">
</div>

<h2 class="cohort-title" id="cohort-title">Major Investor-Owned Utilities</h2>
<p class="cohort-subtitle" id="cohort-subtitle">Ranked by EV Pressure Score (higher = more load/revenue risk)</p>

<div class="ranking-list" id="ranking-list"></div>

<div class="cta-banner">
  <h2>Ready to see the full picture?</h2>
  <p>BlastPoint helps utilities segment EV adopters, identify load growth hotspots, and build targeted programs to capture revenue as your territory electrifies.</p>
  <a href="https://blastpoint.com/contact" target="_blank" rel="noopener">Schedule a briefing →</a>
</div>

<footer>
  Data sources: NREL SLOPE, DOE AFDC, WA DOL EV Population, EIA-861 · Tax credit end date: Sept 30, 2025 · <a href="https://blastpoint.com">BlastPoint</a>
</footer>

<script>
const UTILITY_DATA = __DATA_JSON__;
const COHORT_DISPLAY = __COHORT_DISPLAY__;

const S = {
  activeType: 'IOU',
  activeSize: 'Large',
  search: '',
  expandedId: null,
};

function getCohortKey() { return `${S.activeType} ${S.activeSize}`; }

function renderRows() {
  const cohortKey = getCohortKey();
  const items = (UTILITY_DATA[cohortKey] || [])
    .filter(u => !S.search || u.Utility_Name.toLowerCase().includes(S.search.toLowerCase()));
  const title = document.getElementById('cohort-title');
  title.textContent = COHORT_DISPLAY[cohortKey] || cohortKey;

  const list = document.getElementById('ranking-list');
  if (!items.length) {
    list.innerHTML = '<div style="text-align:center;padding:40px;color:rgba(255,255,255,0.5)">No utilities match your search in this cohort.</div>';
    return;
  }

  list.innerHTML = items.slice(0, 50).map(u => {
    const rankClass = u.Cohort_Rank <= 3 ? 'top3' : '';
    const readinessClass = u.EV_Readiness_Score >= 70 ? '' : (u.EV_Readiness_Score >= 40 ? 'low' : 'verylow');
    const expanded = S.expandedId === u.Utility_ID ? 'expanded' : '';

    const programs = [
      { label: 'EV TOU Rate', val: u.Has_EV_TOU_Rate },
      { label: 'Make-Ready', val: u.Has_Make_Ready_Program },
      { label: 'Charger Rebate', val: u.Has_Charger_Rebate },
    ];

    return `
      <div class="rank-row ${expanded}" data-id="${u.Utility_ID}">
        <div class="rank-num ${rankClass}">#${u.Cohort_Rank}</div>
        <div>
          <div class="rank-utility-name">${u.Utility_Name}</div>
          <div class="rank-utility-meta">${u.State} · ${(u.Customers || 0).toLocaleString()} customers · ${(u.Total_EVs_In_Territory || 0).toLocaleString()} EVs est.</div>
        </div>
        <div class="rank-pressure">
          <div class="rank-pressure-val">${u.EV_Pressure_Score}</div>
          <div class="rank-pressure-label">PRESSURE</div>
        </div>
        <div class="rank-readiness">
          <div class="rank-readiness-val ${readinessClass}">${u.EV_Readiness_Score}</div>
          <div class="rank-pressure-label">READY</div>
        </div>
        <div class="rank-provoke">
          ${u.Full_Provoke || ''}
          <div class="provoke-metrics">
            <div class="metric-pill">
              <div class="metric-pill-val">${u.Provoke_Tax_Credit_Impact || 'N/A'}</div>
              <div class="metric-pill-label">TAX CREDIT IMPACT</div>
            </div>
            <div class="metric-pill">
              <div class="metric-pill-val">${u.Provoke_Used_EV_Momentum || 'N/A'}</div>
              <div class="metric-pill-label">USED EV MOMENTUM</div>
            </div>
            <div class="metric-pill">
              <div class="metric-pill-val">${u.Provoke_Load_Forecast || 'N/A'}</div>
              <div class="metric-pill-label">2030 LOAD FORECAST</div>
            </div>
          </div>
          <div class="programs-row">
            ${programs.map(p => `<span class="program-badge ${p.val === 'Y' ? 'yes' : 'no'}">${p.val === 'Y' ? '✓' : '✗'} ${p.label}</span>`).join('')}
          </div>
        </div>
      </div>
    `;
  }).join('');

  document.querySelectorAll('.rank-row').forEach(row => {
    row.addEventListener('click', () => {
      const id = parseInt(row.dataset.id);
      S.expandedId = S.expandedId === id ? null : id;
      renderRows();
    });
  });
}

document.getElementById('tabs').addEventListener('click', e => {
  if (e.target.classList.contains('tab')) {
    S.activeType = e.target.dataset.type;
    document.querySelectorAll('.tab').forEach(t => t.classList.toggle('active', t === e.target));
    S.expandedId = null;
    renderRows();
  }
});
document.getElementById('subtabs').addEventListener('click', e => {
  if (e.target.classList.contains('subtab')) {
    S.activeSize = e.target.dataset.size;
    document.querySelectorAll('.subtab').forEach(t => t.classList.toggle('active', t === e.target));
    S.expandedId = null;
    renderRows();
  }
});
document.getElementById('search-input').addEventListener('input', e => {
  S.search = e.target.value;
  renderRows();
});

renderRows();
</script>
</body>
</html>
"""


def main():
    print("=" * 70)
    print("EV Pressure Point — HTML Generator")
    print("=" * 70)

    if not XLSX_PATH.exists():
        print(f"✗ {XLSX_PATH.name} not found. Run build_ev_data.py first.")
        return

    print(f"\n[1/3] Loading {XLSX_PATH.name}...")
    rows = load_data()
    print(f"  ✓ {len(rows)} utilities loaded")

    print("\n[2/3] Grouping by cohort...")
    by_cohort = group_by_cohort(rows)
    for cohort in COHORT_ORDER:
        count = len(by_cohort.get(cohort, []))
        print(f"  {cohort:12s}: {count} utilities")

    print("\n[3/3] Generating index.html...")
    logo_base64 = embed_logo()

    # Compute summary stats
    avg_readiness = sum(r['EV_Readiness_Score'] for r in rows) / len(rows) if rows else 0

    html = (HTML_TEMPLATE
            .replace('__LOGO_BASE64__', logo_base64)
            .replace('__DATA_JSON__', json.dumps(by_cohort, default=str))
            .replace('__COHORT_DISPLAY__', json.dumps(COHORT_DISPLAY))
            .replace('__UTILITY_COUNT__', str(len(rows)))
            .replace('__AVG_READINESS__', f"{avg_readiness:.0f}/100")
            )

    with open(OUT_HTML, 'w') as f:
        f.write(html)

    size_kb = OUT_HTML.stat().st_size // 1024
    print(f"  ✓ Generated {OUT_HTML.name} ({size_kb} KB)")
    print(f"\n  Open: file://{OUT_HTML.absolute()}")


if __name__ == '__main__':
    main()
