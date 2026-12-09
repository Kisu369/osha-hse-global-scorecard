"""Build the interactive Global BI Scorecard & Tableau-style Risk Map web app.

Reads data/processed/scorecard_snapshot.json and writes self-contained local
assets in dashboard/ (index.html, styles.css, app.js, data.js) that work
both over file:// and http:// with zero external network/CDN dependencies.
"""

from __future__ import annotations

import json
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parent.parent
SNAPSHOT_PATH = PROJECT_ROOT / "data" / "processed" / "scorecard_snapshot.json"
DASHBOARD_DIR = PROJECT_ROOT / "dashboard"


INDEX_HTML = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>OSHA &amp; HSE Global Compliance Scorecard &amp; Risk Map</title>
  <link rel="stylesheet" href="styles.css" />
</head>
<body>
  <header class="topbar">
    <div class="topbar-brand">
      <div class="brand-badge">HSE</div>
      <div>
        <h1>Multi-Region Regulatory Compliance &amp; Audit Scorecard</h1>
        <p id="header-sub" class="subtitle">Standardized OSHA 29 CFR 1904 &amp; ISO 45001 Global BI Tracker</p>
      </div>
    </div>
    <div class="topbar-controls">
      <div class="rate-toggle" role="group" aria-label="Incident Rate Standard">
        <button id="btn-osha" class="toggle-btn active" data-standard="osha">OSHA 200k (TRIR)</button>
        <button id="btn-iso" class="toggle-btn" data-standard="iso">ISO 45001 1M (TRIFR)</button>
      </div>
      <div class="search-wrap">
        <input id="site-search" type="search" placeholder="Search site, city, or standard..." aria-label="Search sites" />
      </div>
    </div>
  </header>

  <nav class="filter-bar">
    <div class="filter-group">
      <span class="filter-label">Region</span>
      <div id="region-pills" class="pill-row"></div>
    </div>
    <div class="filter-group">
      <span class="filter-label">Risk Tier</span>
      <div id="tier-pills" class="pill-row"></div>
    </div>
  </nav>

  <main class="container">
    <!-- KPI Cards -->
    <section id="kpi-grid" class="kpi-grid" aria-label="Global Key Performance Indicators"></section>

    <!-- Primary BI Row: World Risk Map + Site Drilldown Drawer -->
    <section class="grid-map-row">
      <article class="card map-card">
        <div class="card-header">
          <div>
            <h2>Global Facility Risk Map</h2>
            <p class="card-sub">Bubble size = Headcount &bull; Color = Composite Risk Tier &bull; Click any facility for drilldown</p>
          </div>
          <div class="map-controls">
            <button id="zoom-in" class="icon-btn" title="Zoom In">+</button>
            <button id="zoom-out" class="icon-btn" title="Zoom Out">&minus;</button>
            <button id="zoom-reset" class="icon-btn text-btn" title="Reset Map">Reset</button>
          </div>
        </div>
        <div id="map-viewport" class="map-viewport">
          <svg id="world-map" viewBox="0 0 1000 500" preserveAspectRatio="xMidYMid meet" role="img" aria-label="Global facility compliance risk map"></svg>
          <div id="map-tooltip" class="map-tooltip hidden"></div>
        </div>
        <div class="map-legend">
          <span class="legend-item"><i class="dot critical"></i>Critical (&lt;55 or 2+ Crit CAPA)</span>
          <span class="legend-item"><i class="dot high"></i>High (55-69.9 or 1 Crit CAPA)</span>
          <span class="legend-item"><i class="dot moderate"></i>Moderate (70-84.9)</span>
          <span class="legend-item"><i class="dot low"></i>Low (&ge;85)</span>
        </div>
      </article>

      <aside id="drilldown-panel" class="card drilldown-card">
        <div class="card-header">
          <div>
            <h2 id="drill-title">Regional Compliance Breakdown</h2>
            <p id="drill-sub" class="card-sub">Select a site pin on the map or table to inspect facility metrics</p>
          </div>
          <button id="drill-clear" class="icon-btn text-btn hidden">All Sites</button>
        </div>
        <div id="drill-body" class="drill-body"></div>
      </aside>
    </section>

    <!-- Secondary BI Row: Reporting Lag Reduction + Incident Trend -->
    <section class="grid-charts-row">
      <article class="card">
        <div class="card-header">
          <div>
            <h2>Compliance Reporting Lag: Legacy Manual vs. VBA Automated</h2>
            <p id="lag-sub" class="card-sub">Mean calendar days from month-end close to global BI reconciliation</p>
          </div>
        </div>
        <div id="lag-chart" class="chart-box"></div>
      </article>

      <article class="card">
        <div class="card-header">
          <div>
            <h2 id="trend-title">12-Month Standardized Incident Rate Trend</h2>
            <p class="card-sub">Harmonized across NA (200k), EMEA (1M), APAC (1M), and LATAM (Mixed)</p>
          </div>
        </div>
        <div id="trend-chart" class="chart-box"></div>
      </article>
    </section>

    <!-- Bottom Tabbed Workbench: Site Scorecard | Audit & CAPA Queue | Regulatory Crosswalk -->
    <section class="card workbench-card">
      <div class="tab-header">
        <div class="tabs" role="tablist">
          <button class="tab-btn active" data-tab="sites">Site Compliance Leaderboard</button>
          <button class="tab-btn" data-tab="audits">Audit &amp; CAPA Queue</button>
          <button class="tab-btn" data-tab="domains">Control Domain Hotspots</button>
          <button class="tab-btn" data-tab="crosswalk">Multi-Region Standardization Crosswalk</button>
        </div>
        <div id="table-count" class="table-count"></div>
      </div>
      <div id="tab-content" class="table-wrap"></div>
    </section>
  </main>

  <script src="data.js"></script>
  <script src="app.js"></script>
</body>
</html>
"""


STYLES_CSS = """:root {
  --navy: #0f2744;
  --navy-mid: #1e3a5f;
  --slate-bg: #f1f5f9;
  --card-bg: #ffffff;
  --border: #cbd5e1;
  --text: #0f172a;
  --muted: #475569;
  --critical: #dc2626;
  --high: #ea580c;
  --moderate: #d97706;
  --low: #16a34a;
  --blue: #2563eb;
}

* { box-sizing: border-box; margin: 0; padding: 0; }

body {
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
  background: var(--slate-bg);
  color: var(--text);
  line-height: 1.45;
}

.topbar {
  background: linear-gradient(135deg, #0b1e36 0%, #16365c 100%);
  color: #fff;
  padding: 16px 24px;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
}

.topbar-brand { display: flex; align-items: center; gap: 14px; }
.brand-badge {
  width: 44px; height: 44px; border-radius: 10px;
  background: #2563eb; color: #fff; font-weight: 800; font-size: 15px;
  display: grid; place-items: center; letter-spacing: 0.5px;
}
.topbar h1 { font-size: 18px; font-weight: 700; }
.subtitle { font-size: 12px; color: #cbd5e1; margin-top: 2px; }

.topbar-controls { display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }
.rate-toggle {
  display: inline-flex; background: rgba(255,255,255,0.12);
  padding: 3px; border-radius: 8px; border: 1px solid rgba(255,255,255,0.18);
}
.toggle-btn {
  border: none; background: transparent; color: #e2e8f0;
  padding: 6px 12px; border-radius: 6px; font-size: 12px; font-weight: 600; cursor: pointer;
}
.toggle-btn.active { background: #fff; color: var(--navy); }

.search-wrap input {
  background: rgba(255,255,255,0.12); border: 1px solid rgba(255,255,255,0.22);
  color: #fff; padding: 7px 12px; border-radius: 8px; width: 240px; font-size: 13px;
}
.search-wrap input::placeholder { color: #cbd5e1; }

.filter-bar {
  background: #fff; border-bottom: 1px solid var(--border);
  padding: 10px 24px; display: flex; flex-wrap: wrap; gap: 24px; align-items: center;
}
.filter-group { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
.filter-label { font-size: 11px; font-weight: 700; text-transform: uppercase; color: var(--muted); letter-spacing: 0.6px; }
.pill-row { display: flex; gap: 6px; flex-wrap: wrap; }
.pill {
  border: 1px solid var(--border); background: #f8fafc; color: var(--text);
  padding: 5px 11px; border-radius: 999px; font-size: 12px; font-weight: 600; cursor: pointer;
}
.pill:hover { border-color: var(--blue); }
.pill.active { background: var(--navy); color: #fff; border-color: var(--navy); }

.container { max-width: 1460px; margin: 0 auto; padding: 20px 24px 40px; display: flex; flex-direction: column; gap: 18px; }

.kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 14px; }
.kpi-card {
  background: var(--card-bg); border: 1px solid var(--border); border-radius: 12px;
  padding: 14px 16px; box-shadow: 0 1px 2px rgba(15,23,42,0.04);
}
.kpi-card.highlight { border-color: #86efac; background: linear-gradient(180deg, #f0fdf4 0%, #ffffff 100%); }
.kpi-label { font-size: 11px; font-weight: 700; text-transform: uppercase; color: var(--muted); letter-spacing: 0.4px; }
.kpi-value { font-size: 26px; font-weight: 800; color: var(--navy); margin-top: 4px; }
.kpi-card.highlight .kpi-value { color: #15803d; }
.kpi-meta { font-size: 12px; color: var(--muted); margin-top: 4px; }

.grid-map-row { display: grid; grid-template-columns: 1.65fr 1fr; gap: 16px; }
.grid-charts-row { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
@media (max-width: 1080px) {
  .grid-map-row, .grid-charts-row { grid-template-columns: 1fr; }
}

.card {
  background: var(--card-bg); border: 1px solid var(--border); border-radius: 12px;
  padding: 16px 18px; box-shadow: 0 1px 3px rgba(15,23,42,0.05);
}
.card-header { display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; margin-bottom: 12px; }
.card-header h2 { font-size: 15px; font-weight: 700; color: var(--navy); }
.card-sub { font-size: 12px; color: var(--muted); margin-top: 2px; }

.map-controls { display: flex; gap: 6px; }
.icon-btn {
  border: 1px solid var(--border); background: #f8fafc; color: var(--navy);
  min-width: 30px; height: 28px; border-radius: 6px; font-weight: 700; cursor: pointer;
}
.icon-btn.text-btn { padding: 0 10px; font-size: 12px; }
.icon-btn:hover { background: #e2e8f0; }

.map-viewport {
  position: relative; background: #eef4fa; border: 1px solid #dbe4ee;
  border-radius: 10px; overflow: hidden; height: 390px;
}
#world-map { width: 100%; height: 100%; display: block; cursor: grab; }
#world-map:active { cursor: grabbing; }
.landmass { fill: #dbe5f0; stroke: #b8c7d9; stroke-width: 0.7; }
.graticule { stroke: #d4e0ec; stroke-width: 0.5; stroke-dasharray: 3 3; fill: none; }
.equator { stroke: #bfd0e2; stroke-width: 0.8; fill: none; }

.site-pin { cursor: pointer; transition: transform 0.15s ease; }
.site-pin:hover circle.pin-core { stroke: #0f172a; stroke-width: 2; }
.site-pin.selected circle.pin-core { stroke: #0f172a; stroke-width: 2.5; }

.map-tooltip {
  position: absolute; pointer-events: none; background: rgba(15, 39, 68, 0.96);
  color: #fff; padding: 10px 12px; border-radius: 8px; font-size: 12px;
  min-width: 220px; box-shadow: 0 8px 20px rgba(0,0,0,0.25); z-index: 10;
}
.hidden { display: none !important; }

.map-legend { display: flex; flex-wrap: wrap; gap: 16px; margin-top: 10px; font-size: 12px; color: var(--muted); }
.legend-item { display: inline-flex; align-items: center; gap: 6px; }
.dot { width: 10px; height: 10px; border-radius: 50%; display: inline-block; }
.dot.critical { background: var(--critical); }
.dot.high { background: var(--high); }
.dot.moderate { background: var(--moderate); }
.dot.low { background: var(--low); }

.drill-body { display: flex; flex-direction: column; gap: 12px; max-height: 410px; overflow-y: auto; }
.reg-row {
  border: 1px solid var(--border); border-radius: 8px; padding: 10px 12px; background: #f8fafc;
}
.reg-row-top { display: flex; justify-content: space-between; align-items: center; font-weight: 700; font-size: 13px; color: var(--navy); }
.reg-row-metrics { display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; margin-top: 8px; font-size: 12px; }
.mini-stat span { display: block; color: var(--muted); font-size: 10px; text-transform: uppercase; }
.mini-stat strong { font-size: 13px; color: var(--text); }

.drill-site-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
.drill-box { background: #f8fafc; border: 1px solid var(--border); border-radius: 8px; padding: 8px 10px; }
.drill-box span { display: block; font-size: 10px; text-transform: uppercase; color: var(--muted); font-weight: 700; }
.drill-box strong { font-size: 15px; color: var(--navy); }

.badge {
  display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 700;
}
.badge-Critical { background: #fee2e2; color: #991b1b; }
.badge-High { background: #ffedd5; color: #9a3412; }
.badge-Moderate { background: #fef9c3; color: #854d0e; }
.badge-Low { background: #dcfce7; color: #166534; }

.chart-box { width: 100%; height: 250px; }
.chart-box svg { width: 100%; height: 100%; }

.tab-header { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; margin-bottom: 12px; border-bottom: 1px solid var(--border); padding-bottom: 10px; }
.tabs { display: flex; gap: 6px; flex-wrap: wrap; }
.tab-btn {
  border: 1px solid transparent; background: #f1f5f9; color: var(--muted);
  padding: 7px 13px; border-radius: 8px; font-size: 12px; font-weight: 700; cursor: pointer;
}
.tab-btn.active { background: var(--navy); color: #fff; }
.table-count { font-size: 12px; color: var(--muted); font-weight: 600; }

.table-wrap { overflow-x: auto; max-height: 440px; }
table { width: 100%; border-collapse: collapse; font-size: 12px; }
th, td { padding: 7px 8px; border-bottom: 1px solid #e2e8f0; text-align: left; vertical-align: top; }
th { background: #f8fafc; position: sticky; top: 0; font-weight: 700; color: var(--navy); z-index: 2; white-space: nowrap; }
tr.clickable:hover { background: #eff6ff; cursor: pointer; }
td.nowrap { white-space: nowrap; }
td.wrap { white-space: normal; min-width: 190px; }
td.wrap-sm { white-space: normal; min-width: 120px; max-width: 210px; }
"""


APP_JS = r"""(function () {
  const DATA = window.SCORECARD_DATA;
  if (!DATA) return;

  const TIER_COLORS = {
    Critical: "#dc2626",
    High: "#ea580c",
    Moderate: "#d97706",
    Low: "#16a34a"
  };

  // Simplified geographic continent polygons in [lon, lat]
  const LANDMASSES = [
    // North & Central America
    [[-166,65],[-156,71],[-140,70],[-115,69],[-95,70],[-82,63],[-79,52],[-64,60],[-55,52],[-66,45],[-70,42],[-74,40.5],[-76,37],[-80,25],[-83,29],[-89,30],[-95,29],[-96,19],[-87,21],[-83,10],[-78,8.5],[-85,10],[-100,17],[-110,23],[-117,32],[-122.5,37.8],[-124.5,48],[-135,57],[-152,60],[-166,65]],
    // Greenland
    [[-52,60],[-43,60],[-22,70],[-18,81],[-50,82],[-70,77],[-55,68],[-52,60]],
    // Cuba
    [[-85,22],[-75,20],[-74,21],[-83,23],[-85,22]],
    // South America
    [[-78,9],[-71,12],[-61,10],[-48,0],[-35,-8],[-43,-23],[-46,-24],[-53,-34],[-58,-35],[-66,-43],[-68,-55],[-74,-52],[-71.5,-33],[-70,-18],[-77,-12],[-81,-2],[-78,9]],
    // Continental Europe & Scandinavia
    [[-6,36],[-9,39],[-9,43],[-4.5,48],[0,49.5],[4,52],[8.5,57],[10,59],[5,60],[28,71],[40,68],[44,66],[60,68],[60,52],[40,46],[34,45],[29,41],[24,38],[20,40],[14,45],[12,45],[18,40],[16,38],[12,42],[9,44.4],[5,43],[2,41],[0,39],[-6,36]],
    // Great Britain
    [[-5.5,50],[-5,54],[-6,58],[-2,58],[1.7,52.5],[1.3,51],[-5.5,50]],
    // Ireland
    [[-10,51.5],[-10,54.5],[-6,55],[-6,52],[-10,51.5]],
    // Africa
    [[-6,35.8],[10,37],[15,32],[32,31],[43,12.5],[51,12],[40,-4],[35,-24],[18.5,-34],[14,-22],[9,0],[5,4],[-17,15],[-15,24],[-6,35.8]],
    // Madagascar
    [[44,-25],[49,-12],[50,-16],[47,-25],[44,-25]],
    // Asia & Middle East
    [[60,52],[60,68],[90,73],[135,71],[178,66],[160,52],[142,50],[132,43],[129,35],[126,38],[118,39],[122,31],[114,22],[109,12],[101,13],[104,1.3],[100,6],[97,16],[90,22],[80,13],[77.5,8],[72.8,19],[67,25],[56,26],[49,29],[59,22],[45,13],[34,30],[27,40],[41,41],[50,40],[53,46],[60,52]],
    // Japan
    [[130,31],[135,34],[140,36],[145,44],[140,42],[136,37],[130,34],[130,31]],
    // Borneo
    [[109,0],[112,3],[118,6],[117,-3],[109,0]],
    // Sumatra & Java
    [[95,5],[105,-6],[114,-8],[105,-7],[98,1],[95,5]],
    // Philippines
    [[120,18],[123,14],[126,7],[122,9],[120,18]],
    // Australia
    [[114,-22],[123,-17],[131,-12],[136,-12],[142,-11],[146,-18],[153,-27],[150,-37],[141,-38],[135,-34],[124,-34],[115,-34],[113,-26],[114,-22]],
    // New Zealand
    [[167,-46],[174,-41],[178,-37],[173,-35],[174,-42],[167,-46]]
  ];

  const state = {
    region: "ALL",
    tier: "ALL",
    standard: "osha", // "osha" (200k) | "iso" (1M)
    search: "",
    selectedSiteId: null,
    activeTab: "sites",
    zoom: 1,
    panX: 0,
    panY: 0
  };

  function projX(lon) { return ((lon + 180) / 360) * 1000; }
  function projY(lat) { return ((90 - lat) / 180) * 500; }

  function polyToPath(coords) {
    return coords.map((pt, i) => `${i === 0 ? "M" : "L"}${projX(pt[0]).toFixed(1)},${projY(pt[1]).toFixed(1)}`).join(" ") + " Z";
  }

  function filteredSites() {
    const q = state.search.trim().toLowerCase();
    return DATA.sites.filter(s => {
      if (state.region !== "ALL" && s.region !== state.region) return false;
      if (state.tier !== "ALL" && s.risk_tier !== state.tier) return false;
      if (q) {
        const hay = `${s.site_id} ${s.site_name} ${s.country} ${s.city} ${s.regulatory_framework} ${s.facility_type}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }

  function formatRate(site) {
    if (state.standard === "iso") {
      return `${site.trifr_1m.toFixed(2)} (1M)`;
    }
    return `${site.trir_200k.toFixed(2)} (200k)`;
  }

  function renderPills() {
    const regions = ["ALL", "NA", "EMEA", "APAC", "LATAM"];
    const regCounts = { ALL: DATA.sites.length };
    DATA.sites.forEach(s => { regCounts[s.region] = (regCounts[s.region] || 0) + 1; });
    document.getElementById("region-pills").innerHTML = regions.map(r => `
      <button class="pill ${state.region === r ? "active" : ""}" data-region="${r}">
        ${r === "ALL" ? "All Regions" : r} (${regCounts[r] || 0})
      </button>
    `).join("");

    const tiers = ["ALL", "Critical", "High", "Moderate", "Low"];
    const tierCounts = { ALL: DATA.sites.length };
    DATA.sites.forEach(s => { tierCounts[s.risk_tier] = (tierCounts[s.risk_tier] || 0) + 1; });
    document.getElementById("tier-pills").innerHTML = tiers.map(t => `
      <button class="pill ${state.tier === t ? "active" : ""}" data-tier="${t}">
        ${t === "ALL" ? "All Tiers" : t} (${tierCounts[t] || 0})
      </button>
    `).join("");
  }

  function renderKpis(sites) {
    const totalHrs = sites.reduce((a, s) => a + s.total_exposure_hours, 0);
    const totalRec = sites.reduce((a, s) => a + s.total_recordable_cases, 0);
    const totalDart = sites.reduce((a, s) => a + s.dart_cases, 0);
    const totalHc = sites.reduce((a, s) => a + s.headcount, 0);
    const avgScore = sites.length ? sites.reduce((a, s) => a + s.compliance_score, 0) / sites.length : 0;
    const overdue = sites.reduce((a, s) => a + s.open_overdue, 0);
    const critCapas = sites.reduce((a, s) => a + s.critical_open_capas, 0);

    const denom = state.standard === "iso" ? 1000000 : 200000;
    const rateLabel = state.standard === "iso" ? "TRIFR (per 1M hrs)" : "TRIR (per 200k hrs)";
    const dartLabel = state.standard === "iso" ? "DART (per 1M hrs)" : "DART (per 200k hrs)";
    const rateVal = totalHrs > 0 ? ((totalRec * denom) / totalHrs).toFixed(3) : "0.000";
    const dartVal = totalHrs > 0 ? ((totalDart * denom) / totalHrs).toFixed(3) : "0.000";

    const legLag = sites.length ? sites.reduce((a, s) => a + s.avg_lag_legacy_days, 0) / sites.length : 0;
    const autoLag = sites.length ? sites.reduce((a, s) => a + s.avg_lag_automated_days, 0) / sites.length : 0;
    const lagRed = legLag > 0 ? (((legLag - autoLag) / legLag) * 100).toFixed(1) : "0.0";

    document.getElementById("kpi-grid").innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">Active Sites Monitored</div>
        <div class="kpi-value">${sites.length} <span style="font-size:14px;font-weight:600;color:#64748b">/ ${DATA.global_kpis.total_sites}</span></div>
        <div class="kpi-meta">${totalHc.toLocaleString()} FTE across ${new Set(sites.map(s => s.country)).size} countries</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">${rateLabel}</div>
        <div class="kpi-value">${rateVal}</div>
        <div class="kpi-meta">${dartLabel}: <strong>${dartVal}</strong></div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Avg Compliance Score</div>
        <div class="kpi-value">${avgScore.toFixed(1)}<span style="font-size:14px;color:#64748b"> / 100</span></div>
        <div class="kpi-meta">${sites.filter(s => s.risk_tier === "Critical" || s.risk_tier === "High").length} Critical/High hotspot sites</div>
      </div>
      <div class="kpi-card highlight">
        <div class="kpi-label">Reporting Lag Reduction</div>
        <div class="kpi-value">&minus;${lagRed}%</div>
        <div class="kpi-meta">${legLag.toFixed(2)}d manual &rarr; ${autoLag.toFixed(2)}d VBA automated</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Overdue &amp; Critical CAPAs</div>
        <div class="kpi-value">${overdue}</div>
        <div class="kpi-meta"><strong style="color:#dc2626">${critCapas}</strong> Critical severity open</div>
      </div>
    `;
  }

  function renderMap(sites) {
    const svg = document.getElementById("world-map");
    const tooltip = document.getElementById("map-tooltip");
    const vbW = 1000 / state.zoom;
    const vbH = 500 / state.zoom;
    const vbX = Math.max(0, Math.min(1000 - vbW, state.panX));
    const vbY = Math.max(0, Math.min(500 - vbH, state.panY));
    state.panX = vbX;
    state.panY = vbY;
    svg.setAttribute("viewBox", `${vbX.toFixed(1)} ${vbY.toFixed(1)} ${vbW.toFixed(1)} ${vbH.toFixed(1)}`);

    let parts = [];
    // Graticules
    for (let lon = -150; lon <= 150; lon += 30) {
      const x = projX(lon);
      parts.push(`<line class="graticule" x1="${x}" y1="0" x2="${x}" y2="500"/>`);
    }
    for (let lat = -60; lat <= 60; lat += 30) {
      const y = projY(lat);
      parts.push(`<line class="${lat === 0 ? "equator" : "graticule"}" x1="0" y1="${y}" x2="1000" y2="${y}"/>`);
    }

    // Continents
    LANDMASSES.forEach(poly => {
      parts.push(`<path class="landmass" d="${polyToPath(poly)}"/>`);
    });

    // Site Pins (render Low first so Critical/High sit on top)
    const order = { Low: 1, Moderate: 2, High: 3, Critical: 4 };
    const sorted = [...sites].sort((a, b) => order[a.risk_tier] - order[b.risk_tier]);

    sorted.forEach(s => {
      const cx = projX(s.longitude);
      const cy = projY(s.latitude);
      const r = (4.2 + (s.headcount / 780) * 5.2) / Math.sqrt(state.zoom);
      const color = TIER_COLORS[s.risk_tier] || "#2563eb";
      const isSel = state.selectedSiteId === s.site_id;
      const halo = (s.risk_tier === "Critical" || isSel)
        ? `<circle cx="${cx}" cy="${cy}" r="${(r * 1.9).toFixed(2)}" fill="${color}" fill-opacity="0.24"/>`
        : "";
      parts.push(`
        <g class="site-pin ${isSel ? "selected" : ""}" data-site="${s.site_id}">
          ${halo}
          <circle class="pin-core" cx="${cx}" cy="${cy}" r="${r.toFixed(2)}" fill="${color}" fill-opacity="0.88" stroke="#ffffff" stroke-width="${(1.1 / Math.sqrt(state.zoom)).toFixed(2)}"/>
        </g>
      `);
    });

    svg.innerHTML = parts.join("");

    // Attach hover + click handlers
    svg.querySelectorAll(".site-pin").forEach(el => {
      const sid = el.getAttribute("data-site");
      const site = DATA.sites.find(x => x.site_id === sid);
      el.addEventListener("mouseenter", evt => {
        tooltip.innerHTML = `
          <div style="font-weight:700;font-size:13px;margin-bottom:4px">${site.site_id}: ${site.site_name}</div>
          <div style="color:#cbd5e1;margin-bottom:6px">${site.city}, ${site.country} &bull; ${site.regulatory_framework}</div>
          <div>Score: <strong>${site.compliance_score}/100</strong> (${site.risk_tier})</div>
          <div>Rate: <strong>${formatRate(site)}</strong> &bull; Overdue CAPAs: <strong>${site.open_overdue}</strong></div>
          <div>Lag Reduction: <strong>${site.avg_lag_legacy_days}d &rarr; ${site.avg_lag_automated_days}d (&minus;${site.lag_reduction_pct}%)</strong></div>
        `;
        tooltip.classList.remove("hidden");
        positionTooltip(evt);
      });
      el.addEventListener("mousemove", positionTooltip);
      el.addEventListener("mouseleave", () => tooltip.classList.add("hidden"));
      el.addEventListener("click", () => {
        state.selectedSiteId = sid;
        renderAll();
      });
    });

    function positionTooltip(evt) {
      const rect = document.getElementById("map-viewport").getBoundingClientRect();
      const left = Math.min(rect.width - 235, Math.max(8, evt.clientX - rect.left + 12));
      const top = Math.min(rect.height - 130, Math.max(8, evt.clientY - rect.top + 12));
      tooltip.style.left = `${left}px`;
      tooltip.style.top = `${top}px`;
    }
  }

  function renderDrilldown(sites) {
    const titleEl = document.getElementById("drill-title");
    const subEl = document.getElementById("drill-sub");
    const clearBtn = document.getElementById("drill-clear");
    const bodyEl = document.getElementById("drill-body");

    const selected = state.selectedSiteId ? DATA.sites.find(s => s.site_id === state.selectedSiteId) : null;
    if (selected) {
      clearBtn.classList.remove("hidden");
      titleEl.textContent = `${selected.site_id} — ${selected.site_name}`;
      subEl.textContent = `${selected.city}, ${selected.country} • ${selected.regulatory_framework}`;
      const siteAudits = DATA.audits.filter(a => a.site_id === selected.site_id);
      const openAudits = siteAudits.filter(a => a.status.startsWith("Open"));
      const rateDisplay = state.standard === "iso" ? `${selected.trifr_1m.toFixed(3)} TRIFR` : `${selected.trir_200k.toFixed(3)} TRIR`;

      bodyEl.innerHTML = `
        <div style="display:flex;align-items:center;justify-content:space-between;">
          <span class="badge badge-${selected.risk_tier}">${selected.risk_tier} Risk</span>
          <span style="font-size:12px;color:#475569">${selected.facility_type} &bull; ${selected.headcount} FTE</span>
        </div>
        <div class="drill-site-grid">
          <div class="drill-box"><span>Compliance Score</span><strong>${selected.compliance_score} / 100</strong></div>
          <div class="drill-box"><span>Incident Rate</span><strong>${rateDisplay}</strong></div>
          <div class="drill-box"><span>Training Completion</span><strong>${selected.training_completion_pct}%</strong></div>
          <div class="drill-box"><span>CAPA On-Time Rate</span><strong>${selected.capa_on_time_pct}%</strong></div>
          <div class="drill-box"><span>Reporting Lag Shift</span><strong>${selected.avg_lag_legacy_days}d &rarr; ${selected.avg_lag_automated_days}d</strong></div>
          <div class="drill-box"><span>Lag Reduction</span><strong style="color:#15803d">&minus;${selected.lag_reduction_pct}%</strong></div>
        </div>
        <div style="font-size:12px;font-weight:700;color:#0f2744;margin-top:4px">Open CAPAs (${openAudits.length} of ${siteAudits.length} total findings)</div>
        ${openAudits.length ? openAudits.slice(0, 5).map(a => `
          <div class="reg-row">
            <div class="reg-row-top">
              <span>${a.audit_id} &bull; ${a.control_domain}</span>
              <span class="badge badge-${a.severity === "Critical" ? "Critical" : a.severity === "Major" ? "High" : "Moderate"}">${a.severity}</span>
            </div>
            <div style="font-size:11px;color:#475569;margin-top:4px">${a.finding_summary}</div>
            <div style="font-size:11px;color:#64748b;margin-top:4px">Status: <strong>${a.status}</strong> &bull; Due: ${a.due_date}</div>
          </div>
        `).join("") : '<div class="reg-row" style="font-size:12px;color:#15803d">No open CAPAs at this facility.</div>'}
      `;
      return;
    }

    clearBtn.classList.add("hidden");
    titleEl.textContent = "Regional Compliance Breakdown";
    subEl.textContent = "Click any site on the map or table for facility-level CAPA drilldown";

    const regions = ["NA", "EMEA", "APAC", "LATAM"];
    bodyEl.innerHTML = regions.map(reg => {
      const rs = sites.filter(s => s.region === reg);
      if (!rs.length) return "";
      const hrs = rs.reduce((a, s) => a + s.total_exposure_hours, 0);
      const rec = rs.reduce((a, s) => a + s.total_recordable_cases, 0);
      const denom = state.standard === "iso" ? 1000000 : 200000;
      const rate = hrs > 0 ? ((rec * denom) / hrs).toFixed(3) : "0.000";
      const score = (rs.reduce((a, s) => a + s.compliance_score, 0) / rs.length).toFixed(1);
      const leg = (rs.reduce((a, s) => a + s.avg_lag_legacy_days, 0) / rs.length).toFixed(1);
      const aut = (rs.reduce((a, s) => a + s.avg_lag_automated_days, 0) / rs.length).toFixed(1);
      const red = leg > 0 ? (((leg - aut) / leg) * 100).toFixed(1) : "0.0";
      return `
        <div class="reg-row">
          <div class="reg-row-top">
            <span>${reg} (${rs.length} sites)</span>
            <span style="color:#15803d">&minus;${red}% lag</span>
          </div>
          <div class="reg-row-metrics">
            <div class="mini-stat"><span>${state.standard === "iso" ? "TRIFR 1M" : "TRIR 200k"}</span><strong>${rate}</strong></div>
            <div class="mini-stat"><span>Avg Score</span><strong>${score}/100</strong></div>
            <div class="mini-stat"><span>Lag Shift</span><strong>${leg}d &rarr; ${aut}d</strong></div>
          </div>
        </div>
      `;
    }).join("");
  }

  function renderLagChart() {
    const trends = DATA.monthly_trends;
    const W = 580, H = 230, padL = 44, padR = 16, padT = 22, padB = 34;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;
    const maxY = 16;
    const bw = (plotW / trends.length) * 0.62;
    const step = plotW / trends.length;

    let bars = [];
    for (let y = 0; y <= 16; y += 4) {
      const py = padT + plotH - (y / maxY) * plotH;
      bars.push(`<line x1="${padL}" y1="${py}" x2="${W - padR}" y2="${py}" stroke="#e2e8f0" stroke-width="1"/>`);
      bars.push(`<text x="${padL - 8}" y="${py + 4}" text-anchor="end" font-size="10" fill="#64748b">${y}d</text>`);
    }

    // Cutover divider between month index 5 and 6
    const cutX = padL + 6 * step;
    bars.push(`<line x1="${cutX}" y1="${padT}" x2="${cutX}" y2="${H - padB}" stroke="#0f2744" stroke-dasharray="4 3" stroke-width="1.5"/>`);
    bars.push(`<text x="${cutX + 6}" y="${padT + 10}" font-size="10" font-weight="700" fill="#15803d">VBA Automation Go-Live</text>`);

    trends.forEach((m, i) => {
      const x = padL + i * step + (step - bw) / 2;
      const totalH = (m.avg_reporting_lag_days / maxY) * plotH;
      const subH = (m.avg_submission_lag_days / maxY) * plotH;
      const recH = Math.max(0, totalH - subH);
      const yTop = padT + plotH - totalH;
      const isAuto = m.automation_phase === "VBA_Automated";
      const subColor = isAuto ? "#16a34a" : "#94a3b8";
      const recColor = isAuto ? "#86efac" : "#ef4444";

      bars.push(`<rect x="${x}" y="${yTop}" width="${bw}" height="${recH}" fill="${recColor}" rx="2"><title>${m.period_month}: Reconciliation Lag ${m.avg_reconciliation_lag_days}d | Total ${m.avg_reporting_lag_days}d</title></rect>`);
      bars.push(`<rect x="${x}" y="${yTop + recH}" width="${bw}" height="${subH}" fill="${subColor}"><title>${m.period_month}: Submission Lag ${m.avg_submission_lag_days}d</title></rect>`);
      bars.push(`<text x="${x + bw / 2}" y="${yTop - 4}" text-anchor="middle" font-size="9.5" font-weight="700" fill="#0f172a">${m.avg_reporting_lag_days.toFixed(1)}</text>`);
      bars.push(`<text x="${x + bw / 2}" y="${H - 14}" text-anchor="middle" font-size="9.5" fill="#475569">${m.period_month.slice(2)}</text>`);
    });

    document.getElementById("lag-chart").innerHTML = `
      <svg viewBox="0 0 ${W} ${H}">
        ${bars.join("")}
        <rect x="${padL}" y="4" width="10" height="10" fill="#ef4444"/><text x="${padL + 14}" y="13" font-size="10" fill="#475569">Manual Recon Lag</text>
        <rect x="${padL + 125}" y="4" width="10" height="10" fill="#94a3b8"/><text x="${padL + 139}" y="13" font-size="10" fill="#475569">Site Submission</text>
        <rect x="${padL + 235}" y="4" width="10" height="10" fill="#16a34a"/><text x="${padL + 249}" y="13" font-size="10" fill="#475569">VBA Automated</text>
      </svg>
    `;
  }

  function renderTrendChart() {
    const trends = DATA.monthly_trends;
    const isIso = state.standard === "iso";
    document.getElementById("trend-title").textContent = isIso
      ? "12-Month Standardized Incident Rate Trend (ISO 45001 per 1M Hours)"
      : "12-Month Standardized Incident Rate Trend (OSHA per 200,000 Hours)";

    const W = 580, H = 230, padL = 44, padR = 16, padT = 22, padB = 34;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;
    const mult = isIso ? 5 : 1;
    const maxY = isIso ? 10 : 2.0;
    const step = plotW / (trends.length - 1);

    let svgParts = [];
    for (let i = 0; i <= 4; i++) {
      const val = (maxY / 4) * i;
      const py = padT + plotH - (val / maxY) * plotH;
      svgParts.push(`<line x1="${padL}" y1="${py}" x2="${W - padR}" y2="${py}" stroke="#e2e8f0" stroke-width="1"/>`);
      svgParts.push(`<text x="${padL - 8}" y="${py + 4}" text-anchor="end" font-size="10" fill="#64748b">${val.toFixed(1)}</text>`);
    }

    const trirPts = trends.map((m, i) => {
      const x = padL + i * step;
      const v = isIso ? m.trifr_1m : m.trir_200k;
      const y = padT + plotH - (Math.min(maxY, v) / maxY) * plotH;
      return { x, y, v, m: m.period_month };
    });
    const dartPts = trends.map((m, i) => {
      const x = padL + i * step;
      const v = m.dart_rate_200k * mult;
      const y = padT + plotH - (Math.min(maxY, v) / maxY) * plotH;
      return { x, y, v, m: m.period_month };
    });

    const linePath = pts => pts.map((p, i) => `${i === 0 ? "M" : "L"}${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" ");
    svgParts.push(`<path d="${linePath(trirPts)}" fill="none" stroke="#2563eb" stroke-width="2.5"/>`);
    svgParts.push(`<path d="${linePath(dartPts)}" fill="none" stroke="#ea580c" stroke-width="2" stroke-dasharray="4 3"/>`);

    trirPts.forEach((p, i) => {
      svgParts.push(`<circle cx="${p.x}" cy="${p.y}" r="3.5" fill="#2563eb"><title>${p.m}: ${p.v.toFixed(3)}</title></circle>`);
      svgParts.push(`<text x="${p.x}" y="${H - 14}" text-anchor="middle" font-size="9.5" fill="#475569">${p.m.slice(2)}</text>`);
    });
    dartPts.forEach(p => {
      svgParts.push(`<circle cx="${p.x}" cy="${p.y}" r="3" fill="#ea580c"><title>${p.m} DART: ${p.v.toFixed(3)}</title></circle>`);
    });

    document.getElementById("trend-chart").innerHTML = `
      <svg viewBox="0 0 ${W} ${H}">
        ${svgParts.join("")}
        <line x1="${padL}" y1="9" x2="${padL + 16}" y2="9" stroke="#2563eb" stroke-width="2.5"/><text x="${padL + 22}" y="13" font-size="10" fill="#475569">${isIso ? "TRIFR (1M)" : "TRIR (200k)"}</text>
        <line x1="${padL + 115}" y1="9" x2="${padL + 131}" y2="9" stroke="#ea580c" stroke-width="2" stroke-dasharray="4 3"/><text x="${padL + 137}" y="13" font-size="10" fill="#475569">DART Rate</text>
      </svg>
    `;
  }

  function renderWorkbench(sites) {
    const content = document.getElementById("tab-content");
    const countEl = document.getElementById("table-count");

    if (state.activeTab === "sites") {
      countEl.textContent = `Showing ${sites.length} facilities (sorted lowest compliance first)`;
      const isIso = state.standard === "iso";
      content.innerHTML = `
        <table>
          <thead>
            <tr>
              <th>Site ID</th><th>Facility Name</th><th>Region</th><th>Country</th>
              <th>Framework</th><th>${isIso ? "TRIFR (1M)" : "TRIR (200k)"}</th>
              <th>${isIso ? "DART (1M)" : "DART (200k)"}</th><th>Training %</th><th>Overdue CAPAs</th>
              <th>Lag Reduction</th><th>Score</th><th>Risk Tier</th>
            </tr>
          </thead>
          <tbody>
            ${sites.map(s => `
              <tr class="clickable" data-site="${s.site_id}">
                <td class="nowrap"><strong>${s.site_id}</strong></td>
                <td class="wrap-sm">${s.site_name}</td>
                <td class="nowrap">${s.region}</td>
                <td class="nowrap">${s.country}</td>
                <td class="wrap-sm">${s.regulatory_framework}</td>
                <td class="nowrap">${isIso ? s.trifr_1m.toFixed(3) : s.trir_200k.toFixed(3)}</td>
                <td class="nowrap">${isIso ? (s.dart_rate_200k * 5).toFixed(3) : s.dart_rate_200k.toFixed(3)}</td>
                <td class="nowrap">${s.training_completion_pct}%</td>
                <td class="nowrap">${s.open_overdue}</td>
                <td class="nowrap" style="color:#15803d;font-weight:700">${s.avg_lag_legacy_days}d &rarr; ${s.avg_lag_automated_days}d (&minus;${s.lag_reduction_pct}%)</td>
                <td class="nowrap"><strong>${s.compliance_score}</strong></td>
                <td class="nowrap"><span class="badge badge-${s.risk_tier}">${s.risk_tier}</span></td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      `;
      content.querySelectorAll("tr.clickable").forEach(tr => {
        tr.addEventListener("click", () => {
          state.selectedSiteId = tr.getAttribute("data-site");
          renderAll();
        });
      });
    } else if (state.activeTab === "audits") {
      const siteIds = new Set(sites.map(s => s.site_id));
      const openFirst = DATA.audits
        .filter(a => siteIds.has(a.site_id))
        .sort((a, b) => (a.status === "Open - Overdue" ? -1 : 1) - (b.status === "Open - Overdue" ? -1 : 1) || b.days_overdue - a.days_overdue);
      countEl.textContent = `${openFirst.length} audit findings (filtered by active sites)`;
      content.innerHTML = `
        <table>
          <thead>
            <tr>
              <th>Audit ID</th><th>Site</th><th>Region</th><th>Audit Date</th>
              <th>Control Domain</th><th>Regulatory Clause</th><th>Severity</th>
              <th>Finding Summary</th><th>Owner</th><th>Due Date</th><th>Status</th>
            </tr>
          </thead>
          <tbody>
            ${openFirst.slice(0, 120).map(a => `
              <tr>
                <td class="nowrap"><strong>${a.audit_id}</strong></td>
                <td class="nowrap">${a.site_id}</td>
                <td class="nowrap">${a.region}</td>
                <td class="nowrap">${a.audit_date}</td>
                <td class="wrap-sm">${a.control_domain}</td>
                <td class="wrap-sm">${a.regulatory_clause}</td>
                <td class="nowrap"><span class="badge badge-${a.severity === "Critical" ? "Critical" : a.severity === "Major" ? "High" : "Moderate"}">${a.severity}</span></td>
                <td class="wrap">${a.finding_summary}</td>
                <td class="wrap-sm">${a.capa_owner}</td>
                <td class="nowrap">${a.due_date}</td>
                <td class="nowrap"><strong style="color:${a.status === "Open - Overdue" ? "#dc2626" : a.status === "Closed On-Time" ? "#16a34a" : "#0f172a"}">${a.status}</strong></td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      `;
    } else if (state.activeTab === "domains") {
      countEl.textContent = `${DATA.control_domains.length} regulatory control domains`;
      content.innerHTML = `
        <table>
          <thead>
            <tr><th>Control Domain</th><th>Total Findings</th><th>Critical Severity</th><th>Currently Overdue</th><th>Critical Share</th></tr>
          </thead>
          <tbody>
            ${DATA.control_domains.map(d => `
              <tr>
                <td><strong>${d.domain}</strong></td>
                <td>${d.total}</td>
                <td style="color:#dc2626;font-weight:700">${d.critical}</td>
                <td>${d.overdue}</td>
                <td>${((d.critical / d.total) * 100).toFixed(1)}%</td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      `;
    } else {
      countEl.textContent = `${DATA.regional_crosswalk.length} regional regulatory standards harmonized`;
      content.innerHTML = `
        <table>
          <thead>
            <tr>
              <th>Region</th><th>Framework</th><th>Native Base</th><th>Date Format</th>
              <th>Native LTI Term</th><th>Factor &rarr; 200k</th><th>Factor &rarr; 1M</th><th>Harmonization Rule</th>
            </tr>
          </thead>
          <tbody>
            ${DATA.regional_crosswalk.map(c => `
              <tr>
                <td class="nowrap"><strong>${c.region}</strong></td>
                <td class="wrap-sm">${c.framework}</td>
                <td class="wrap-sm">${c.native_denominator}</td>
                <td class="nowrap"><code>${c.native_date_format}</code></td>
                <td class="wrap-sm">${c.native_lti_term}</td>
                <td class="wrap-sm">${c.conversion_to_osha_200k}</td>
                <td class="wrap-sm">${c.conversion_to_iso_1m}</td>
                <td class="wrap">${c.global_standard_mapping}</td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      `;
    }
  }

  function renderAll() {
    document.getElementById("header-sub").textContent =
      `Standardized OSHA 29 CFR 1904 & ISO 45001 Global BI Tracker • ${DATA.global_kpis.total_sites} Facilities Across ${DATA.global_kpis.total_countries} Countries`;
    document.getElementById("lag-sub").textContent =
      `Mean calendar days from month-end close to global BI reconciliation (${DATA.global_kpis.lag_reduction_pct}% reduction post-Jun 2026)`;
    renderPills();
    const sites = filteredSites();
    renderKpis(sites);
    renderMap(sites);
    renderDrilldown(sites);
    renderLagChart();
    renderTrendChart();
    renderWorkbench(sites);
  }

  // Wire UI Events
  document.addEventListener("click", evt => {
    const regBtn = evt.target.closest("[data-region]");
    if (regBtn) {
      state.region = regBtn.getAttribute("data-region");
      state.selectedSiteId = null;
      renderAll();
    }
    const tierBtn = evt.target.closest("[data-tier]");
    if (tierBtn) {
      state.tier = tierBtn.getAttribute("data-tier");
      renderAll();
    }
    const stdBtn = evt.target.closest("[data-standard]");
    if (stdBtn) {
      state.standard = stdBtn.getAttribute("data-standard");
      document.querySelectorAll(".toggle-btn").forEach(b => b.classList.remove("active"));
      stdBtn.classList.add("active");
      renderAll();
    }
    const tabBtn = evt.target.closest("[data-tab]");
    if (tabBtn) {
      state.activeTab = tabBtn.getAttribute("data-tab");
      document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
      tabBtn.classList.add("active");
      renderWorkbench(filteredSites());
    }
  });

  document.getElementById("site-search").addEventListener("input", evt => {
    state.search = evt.target.value;
    renderAll();
  });

  document.getElementById("drill-clear").addEventListener("click", () => {
    state.selectedSiteId = null;
    renderAll();
  });

  document.getElementById("zoom-in").addEventListener("click", () => {
    state.zoom = Math.min(4, state.zoom * 1.4);
    state.panX += (1000 / state.zoom) * 0.14;
    state.panY += (500 / state.zoom) * 0.14;
    renderMap(filteredSites());
  });
  document.getElementById("zoom-out").addEventListener("click", () => {
    state.zoom = Math.max(1, state.zoom / 1.4);
    renderMap(filteredSites());
  });
  document.getElementById("zoom-reset").addEventListener("click", () => {
    state.zoom = 1; state.panX = 0; state.panY = 0;
    renderMap(filteredSites());
  });

  // Drag pan on world map
  let dragging = false, startX = 0, startY = 0;
  const svgEl = document.getElementById("world-map");
  svgEl.addEventListener("mousedown", evt => {
    if (state.zoom <= 1) return;
    dragging = true; startX = evt.clientX; startY = evt.clientY;
  });
  window.addEventListener("mousemove", evt => {
    if (!dragging) return;
    const dx = (evt.clientX - startX) / state.zoom;
    const dy = (evt.clientY - startY) / state.zoom;
    startX = evt.clientX; startY = evt.clientY;
    state.panX -= dx; state.panY -= dy;
    renderMap(filteredSites());
  });
  window.addEventListener("mouseup", () => { dragging = false; });

  renderAll();
})();
"""


def build_dashboard() -> Path:
    DASHBOARD_DIR.mkdir(parents=True, exist_ok=True)
    with SNAPSHOT_PATH.open("r", encoding="utf-8") as f:
        snapshot = json.load(f)

    (DASHBOARD_DIR / "index.html").write_text(INDEX_HTML, encoding="utf-8")
    (DASHBOARD_DIR / "styles.css").write_text(STYLES_CSS, encoding="utf-8")
    (DASHBOARD_DIR / "app.js").write_text(APP_JS, encoding="utf-8")
    (DASHBOARD_DIR / "data.js").write_text(
        "window.SCORECARD_DATA = " + json.dumps(snapshot) + ";\n",
        encoding="utf-8",
    )
    return DASHBOARD_DIR / "index.html"


if __name__ == "__main__":
    out = build_dashboard()
    print(f"Generated interactive BI scorecard & risk map: {out}")
