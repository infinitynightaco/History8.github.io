"""Generate an interactive 3D Globe Flow (Sankey-style) Map HTML from 東亞移民.xlsx."""

import json
from pathlib import Path

from build_east_asia_chart import load_excel_data


COORDS = {
    "China": [108.0, 34.5],
    "Hong Kong": [114.17, 22.32],
    "Japan": [138.25, 36.20],
    "Korea (含南北韓)": [127.5, 37.5],
    "Taiwan": [121.0, 23.7],
}

USA_COORD = [-98.5, 39.5]


HTML_3D_TEMPLATE = """<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>1820–2022 東亞各國移入美國｜3D 地球流量桑基圖</title>
  <style>
    :root {
      --bg: #0b1120;
      --panel: #111827;
      --panel-border: #1e293b;
      --text: #f8fafc;
      --muted: #94a3b8;
      --accent: #3b82f6;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: "Microsoft JhengHei", "PingFang TC", "Noto Sans TC", system-ui, -apple-system, sans-serif;
      background: radial-gradient(circle at 50% 20%, #172554 0%, #0b1120 65%);
      color: var(--text);
      line-height: 1.5;
    }
    .container {
      max-width: 1220px;
      margin: 0 auto;
      padding: 20px 18px 32px;
    }
    header {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: flex-end;
      gap: 12px;
      margin-bottom: 14px;
    }
    h1 {
      margin: 0 0 4px;
      font-size: 1.5rem;
      font-weight: 700;
      color: #f8fafc;
    }
    .subtitle {
      margin: 0;
      font-size: 0.9rem;
      color: var(--muted);
    }
    .period-banner {
      display: flex;
      align-items: center;
      gap: 14px;
      background: rgba(30, 58, 138, 0.55);
      border: 1px solid rgba(96, 165, 250, 0.35);
      padding: 10px 16px;
      border-radius: 12px;
      backdrop-filter: blur(6px);
    }
    .period-year {
      font-size: 1.3rem;
      font-weight: 800;
      color: #ffffff;
    }
    .period-meta {
      font-size: 0.82rem;
      color: #cbd5e1;
      border-left: 1px solid rgba(255, 255, 255, 0.2);
      padding-left: 12px;
    }
    .panel {
      background: rgba(17, 24, 39, 0.88);
      border: 1px solid var(--panel-border);
      border-radius: 14px;
      padding: 16px 18px;
      margin-bottom: 16px;
      box-shadow: 0 8px 28px rgba(0, 0, 0, 0.35);
    }
    .map-stage {
      position: relative;
      width: 100%;
      height: 520px;
      border-radius: 10px;
      overflow: hidden;
      background: radial-gradient(circle at 50% 50%, #0f172a 0%, #020617 100%);
      border: 1px solid #1e293b;
    }
    canvas {
      display: block;
      width: 100%;
      height: 100%;
      cursor: grab;
    }
    canvas:active {
      cursor: grabbing;
    }
    .hud-top {
      position: absolute;
      top: 12px;
      left: 12px;
      right: 12px;
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      pointer-events: none;
      gap: 10px;
    }
    .hud-box {
      pointer-events: auto;
      background: rgba(15, 23, 42, 0.82);
      border: 1px solid rgba(148, 163, 184, 0.25);
      border-radius: 10px;
      padding: 8px 12px;
      font-size: 0.82rem;
      backdrop-filter: blur(6px);
    }
    .legend-list {
      display: flex;
      flex-direction: column;
      gap: 5px;
    }
    .legend-row {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 14px;
    }
    .legend-name {
      display: inline-flex;
      align-items: center;
      gap: 7px;
    }
    .swatch {
      width: 11px;
      height: 11px;
      border-radius: 3px;
      display: inline-block;
    }
    .hud-hint {
      color: #cbd5e1;
      font-size: 0.78rem;
      display: flex;
      align-items: center;
      gap: 8px;
    }
    .mini-btn {
      background: rgba(59, 130, 246, 0.2);
      border: 1px solid rgba(96, 165, 250, 0.45);
      color: #e2e8f0;
      padding: 4px 10px;
      border-radius: 6px;
      font-size: 0.78rem;
      cursor: pointer;
      font-family: inherit;
    }
    .mini-btn:hover {
      background: rgba(59, 130, 246, 0.4);
    }
    .timeline-box {
      display: flex;
      flex-direction: column;
      gap: 12px;
    }
    .timeline-controls {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 10px;
    }
    .btn {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      border: 1px solid #334155;
      background: #1e293b;
      color: #f8fafc;
      padding: 8px 14px;
      border-radius: 9px;
      font-size: 0.9rem;
      font-weight: 600;
      cursor: pointer;
      font-family: inherit;
      transition: all 0.15s ease;
    }
    .btn:hover {
      background: #334155;
    }
    .btn-primary {
      background: #2563eb;
      border-color: #3b82f6;
      color: #ffffff;
      min-width: 108px;
      justify-content: center;
    }
    .btn-primary:hover {
      background: #1d4ed8;
    }
    .btn-primary.paused {
      background: #0d9488;
      border-color: #14b8a6;
    }
    .btn-primary.paused:hover {
      background: #0f766e;
    }
    .speed-select {
      margin-left: auto;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 0.85rem;
      color: var(--muted);
    }
    select {
      padding: 6px 10px;
      border-radius: 8px;
      border: 1px solid #334155;
      font-family: inherit;
      font-size: 0.85rem;
      background: #1e293b;
      color: #f8fafc;
    }
    input[type="range"] {
      width: 100%;
      accent-color: #3b82f6;
      cursor: pointer;
    }
    .ticks {
      display: grid;
      grid-template-columns: repeat(23, minmax(0, 1fr));
      gap: 2px;
      font-size: 0.7rem;
      color: var(--muted);
      text-align: center;
    }
    .tick {
      cursor: pointer;
      padding: 3px 1px;
      border-radius: 5px;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }
    .tick:hover {
      background: #1e293b;
      color: #f8fafc;
    }
    .tick.active {
      background: #2563eb;
      color: #ffffff;
      font-weight: 700;
    }
    .tooltip {
      position: fixed;
      pointer-events: none;
      background: rgba(15, 23, 42, 0.96);
      border: 1px solid rgba(148, 163, 184, 0.3);
      color: #f8fafc;
      padding: 10px 14px;
      border-radius: 9px;
      font-size: 0.84rem;
      box-shadow: 0 10px 25px rgba(0, 0, 0, 0.45);
      z-index: 1000;
      display: none;
      min-width: 220px;
    }
    footer {
      margin-top: 8px;
      padding-top: 12px;
      border-top: 1px solid #1e293b;
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      gap: 8px;
      font-size: 0.88rem;
      color: var(--muted);
    }
    .source-badge {
      font-weight: 700;
      color: #f8fafc;
    }
  </style>
</head>
<body>
  <div class="container">
    <header>
      <div>
        <h1>1820–2022 東亞各國移入美國流量｜3D 地球桑基圖</h1>
        <p class="subtitle">3D 弧線粗細代表該時期各東亞國家／地區佔東亞移入美國的比例，搭配時間軸動態播放流量演變</p>
      </div>
      <div class="period-banner">
        <div class="period-year" id="bannerPeriod">--</div>
        <div class="period-meta" id="bannerMeta">--</div>
      </div>
    </header>

    <section class="panel" style="padding: 12px;">
      <div class="map-stage" id="mapStage">
        <canvas id="globeCanvas"></canvas>
        <div class="hud-top">
          <div class="hud-box">
            <div style="font-weight:700;margin-bottom:6px;color:#e2e8f0;">當期東亞各國移入佔比與人數</div>
            <div class="legend-list" id="hudLegend"></div>
          </div>
          <div class="hud-box hud-hint">
            <span>拖曳旋轉 3D 地球・滾輪縮放・懸停弧線看數據</span>
            <button class="mini-btn" id="resetViewBtn">重設太平洋視角</button>
          </div>
        </div>
      </div>
    </section>

    <section class="panel timeline-box">
      <div class="timeline-controls">
        <button class="btn btn-primary" id="playPauseBtn">⏸ 暫停</button>
        <button class="btn" id="prevBtn">⏮ 上一期</button>
        <button class="btn" id="nextBtn">⏭ 下一期</button>
        <div class="speed-select">
          <label for="speedSelect">播放速度：</label>
          <select id="speedSelect">
            <option value="2400">慢速 (0.5x)</option>
            <option value="1500" selected>標準 (1x)</option>
            <option value="800">快速 (2x)</option>
          </select>
        </div>
      </div>

      <div>
        <input type="range" id="periodSlider" min="0" max="22" step="1" value="0" aria-label="時間軸滑桿" />
        <div class="ticks" id="ticks"></div>
      </div>
    </section>

    <footer>
      <span class="source-badge">資料來源：美國國土安全部移民統計年鑑 2022</span>
      <span>註：1906 年以前為原籍國、1906 年起為最後居住國；Korea 含南韓與北韓；1976 財年含 15 個月。</span>
    </footer>
  </div>

  <div class="tooltip" id="tooltip"></div>

  <script>
    const DATA = __DATA_JSON__;
    const COORDS = __COORDS_JSON__;
    const USA_COORD = __USA_COORD_JSON__;

    // Simplified continent outlines [lon, lat] for crisp 3D globe context
    const CONTINENTS = [
      // Eurasia (focus on East/South/SE Asia + Europe)
      [[-9,36],[0,38],[5,43],[12,44],[15,40],[23,38],[28,41],[35,36],[35,31],[43,13],[51,12],[60,25],[68,23],[77,8],[80,13],[88,22],[97,16],[100,13],[103,1],[104,10],[109,13],[108,21],[114,22],[121,25],[122,31],[120,35],[122,37],[126,38],[129,35],[131,42],[141,53],[160,60],[175,66],[150,71],[110,74],[75,73],[55,70],[30,70],[18,69],[5,61],[2,51],[-5,48],[-9,36]],
      // Japan
      [[130,31],[132,33],[136,34],[140,36],[141,41],[145,44],[141,45],[139,39],[134,35],[130,33],[130,31]],
      // Taiwan
      [[120.1,22.0],[121.5,22.8],[121.9,25.1],[120.8,24.8],[120.1,22.0]],
      // Philippines / Borneo / Sumatra / Java (Southeast Asia islands)
      [[120,14],[122,18],[126,8],[122,7],[120,14]],
      [[109,1],[117,5],[118,-3],[110,-3],[109,1]],
      [[95,5],[105,-6],[102,-5],[95,5]],
      // Australia
      [[114,-22],[122,-17],[131,-12],[136,-12],[142,-11],[150,-22],[153,-28],[150,-37],[140,-38],[131,-32],[121,-34],[115,-34],[114,-22]],
      // North America (focus on USA, Canada, Mexico)
      [[-168,65],[-162,55],[-150,60],[-136,58],[-125,49],[-124,40],[-117,32],[-110,24],[-105,20],[-96,16],[-87,21],[-82,25],[-81,31],[-75,35],[-70,42],[-65,45],[-55,52],[-65,62],[-80,68],[-95,70],[-125,71],[-156,71],[-168,65]],
      // South America
      [[-78,9],[-72,12],[-62,10],[-50,0],[-35,-6],[-39,-18],[-48,-26],[-54,-34],[-65,-42],[-68,-54],[-74,-52],[-73,-40],[-71,-30],[-71,-18],[-81,-5],[-78,9]],
      // Africa
      [[-17,15],[-6,36],[10,37],[25,32],[33,31],[43,12],[51,12],[41,-2],[40,-11],[35,-24],[20,-35],[15,-26],[12,-16],[9,4],[2,6],[-8,4],[-17,15]]
    ];

    let currentIdx = 0;
    let isPlaying = true;
    let intervalMs = 1500;
    let timerId = null;

    // 3D Globe Camera (centered on North Pacific so East Asia -> USA flows across center)
    const DEFAULT_YAW = -172 * Math.PI / 180;
    const DEFAULT_PITCH = 28 * Math.PI / 180;
    let yaw = DEFAULT_YAW;
    let pitch = DEFAULT_PITCH;
    let zoom = 1.05;

    let dragging = false;
    let lastX = 0, lastY = 0;
    let hoverHit = null;
    let renderedArcs = [];
    let animPhase = 0;

    const canvas = document.getElementById("globeCanvas");
    const ctx = canvas.getContext("2d");

    const fmt = n => n.toLocaleString("en-US");
    const fmtPct = p => p.toFixed(1) + "%";

    function shortTick(p) {
      return p.includes(" to ") ? p.split(" to ")[0] : p;
    }

    function initTicks() {
      const el = document.getElementById("ticks");
      el.innerHTML = DATA.periods.map((p, i) =>
        `<div class="tick" data-idx="${i}" title="${p}">${shortTick(p)}</div>`
      ).join("");
      el.querySelectorAll(".tick").forEach(t => {
        t.addEventListener("click", () => {
          setPeriod(Number(t.getAttribute("data-idx")));
          restartTimer();
        });
      });
    }

    function updateHUD() {
      const p = DATA.periods[currentIdx];
      const ea = DATA.east_asia_total[currentIdx];
      const all = DATA.all_total[currentIdx];
      const share = all > 0 ? (ea / all) * 100 : 0;

      document.getElementById("bannerPeriod").textContent = p;
      document.getElementById("bannerMeta").innerHTML =
        `東亞移民總和：<strong>${fmt(ea)}</strong> 人<br>` +
        `全體美國移民：${fmt(all)} 人（東亞佔 ${fmtPct(share)}）`;

      document.getElementById("hudLegend").innerHTML = DATA.countries.map(c => {
        const val = c.values[currentIdx];
        const pct = ea > 0 ? (val / ea) * 100 : 0;
        return `
          <div class="legend-row">
            <span class="legend-name"><span class="swatch" style="background:${c.color}"></span>${c.name}</span>
            <span style="font-weight:600;color:#f8fafc;">${fmtPct(pct)} <span style="color:#94a3b8;font-weight:400;">(${fmt(val)})</span></span>
          </div>
        `;
      }).join("");

      document.getElementById("periodSlider").value = currentIdx;
      document.querySelectorAll(".tick").forEach((t, i) => {
        t.classList.toggle("active", i === currentIdx);
      });

      const btn = document.getElementById("playPauseBtn");
      if (isPlaying) {
        btn.textContent = "⏸ 暫停";
        btn.classList.remove("paused");
      } else {
        btn.textContent = "▶ 播放";
        btn.classList.add("paused");
      }
    }

    // Convert [lon, lat] + altitude -> 3D rotated camera space [x, y, z]
    function project3D(lonDeg, latDeg, alt = 1.0) {
      const lon = lonDeg * Math.PI / 180;
      const lat = latDeg * Math.PI / 180;
      const x0 = alt * Math.cos(lat) * Math.sin(lon);
      const y0 = alt * Math.sin(lat);
      const z0 = alt * Math.cos(lat) * Math.cos(lon);

      // Rotate around Y (yaw)
      const cy = Math.cos(yaw), sy = Math.sin(yaw);
      const x1 = x0 * cy - z0 * sy;
      const z1 = x0 * sy + z0 * cy;

      // Rotate around X (pitch)
      const cp = Math.cos(pitch), sp = Math.sin(pitch);
      const y2 = y0 * cp - z1 * sp;
      const z2 = y0 * sp + z1 * cp;

      return { x: x1, y: y2, z: z2 };
    }

    function toScreen(pt, cx, cy, R) {
      return {
        sx: cx + pt.x * R,
        sy: cy - pt.y * R,
        z: pt.z
      };
    }

    // Great-circle slerp between two [lon, lat] points
    function slerpLonLat(c1, c2, t) {
      const lon1 = c1[0] * Math.PI / 180, lat1 = c1[1] * Math.PI / 180;
      const lon2 = c2[0] * Math.PI / 180, lat2 = c2[1] * Math.PI / 180;
      const ax = Math.cos(lat1) * Math.cos(lon1), ay = Math.cos(lat1) * Math.sin(lon1), az = Math.sin(lat1);
      const bx = Math.cos(lat2) * Math.cos(lon2), by = Math.cos(lat2) * Math.sin(lon2), bz = Math.sin(lat2);
      const dot = Math.max(-1, Math.min(1, ax * bx + ay * by + az * bz));
      const omega = Math.acos(dot);
      if (omega < 1e-5) return c1;
      const sinO = Math.sin(omega);
      const wa = Math.sin((1 - t) * omega) / sinO;
      const wb = Math.sin(t * omega) / sinO;
      const rx = wa * ax + wb * bx;
      const ry = wa * ay + wb * by;
      const rz = wa * az + wb * bz;
      return [
        Math.atan2(ry, rx) * 180 / Math.PI,
        Math.atan2(rz, Math.sqrt(rx * rx + ry * ry)) * 180 / Math.PI
      ];
    }

    function drawGlobe() {
      const dpr = window.devicePixelRatio || 1;
      const rect = canvas.getBoundingClientRect();
      if (canvas.width !== Math.round(rect.width * dpr) || canvas.height !== Math.round(rect.height * dpr)) {
        canvas.width = Math.round(rect.width * dpr);
        canvas.height = Math.round(rect.height * dpr);
      }
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);

      const W = rect.width;
      const H = rect.height;
      const cx = W / 2;
      const cy = H / 2 + 12;
      const R = Math.min(W, H) * 0.39 * zoom;

      ctx.clearRect(0, 0, W, H);

      // Atmospheric halo
      const halo = ctx.createRadialGradient(cx, cy, R * 0.92, cx, cy, R * 1.18);
      halo.addColorStop(0, "rgba(56, 189, 248, 0.18)");
      halo.addColorStop(1, "rgba(2, 6, 23, 0)");
      ctx.fillStyle = halo;
      ctx.beginPath();
      ctx.arc(cx, cy, R * 1.18, 0, Math.PI * 2);
      ctx.fill();

      // Ocean sphere
      const ocean = ctx.createRadialGradient(cx - R * 0.3, cy - R * 0.3, R * 0.1, cx, cy, R);
      ocean.addColorStop(0, "#1e3a8a");
      ocean.addColorStop(0.55, "#0f2757");
      ocean.addColorStop(1, "#091534");
      ctx.fillStyle = ocean;
      ctx.beginPath();
      ctx.arc(cx, cy, R, 0, Math.PI * 2);
      ctx.fill();

      ctx.save();
      ctx.beginPath();
      ctx.arc(cx, cy, R, 0, Math.PI * 2);
      ctx.clip();

      // Graticule (lat/lon grid)
      ctx.strokeStyle = "rgba(148, 163, 184, 0.12)";
      ctx.lineWidth = 0.8;
      for (let lat = -60; lat <= 60; lat += 30) {
        ctx.beginPath();
        let started = false;
        for (let lon = -180; lon <= 180; lon += 5) {
          const p = project3D(lon, lat, 1.0);
          if (p.z > 0) {
            const s = toScreen(p, cx, cy, R);
            if (!started) { ctx.moveTo(s.sx, s.sy); started = true; }
            else ctx.lineTo(s.sx, s.sy);
          } else {
            started = false;
          }
        }
        ctx.stroke();
      }
      for (let lon = -180; lon < 180; lon += 30) {
        ctx.beginPath();
        let started = false;
        for (let lat = -85; lat <= 85; lat += 5) {
          const p = project3D(lon, lat, 1.0);
          if (p.z > 0) {
            const s = toScreen(p, cx, cy, R);
            if (!started) { ctx.moveTo(s.sx, s.sy); started = true; }
            else ctx.lineTo(s.sx, s.sy);
          } else {
            started = false;
          }
        }
        ctx.stroke();
      }

      // Continents
      ctx.fillStyle = "rgba(51, 65, 85, 0.85)";
      ctx.strokeStyle = "rgba(148, 163, 184, 0.45)";
      ctx.lineWidth = 1;
      CONTINENTS.forEach(poly => {
        ctx.beginPath();
        let anyVisible = false;
        let first = true;
        poly.forEach(([lon, lat]) => {
          const p = project3D(lon, lat, 1.0);
          // Clamp slightly behind horizon to keep polygon closed cleanly
          const s = toScreen(p, cx, cy, R);
          if (p.z > -0.15) anyVisible = true;
          if (first) { ctx.moveTo(s.sx, s.sy); first = false; }
          else ctx.lineTo(s.sx, s.sy);
        });
        if (anyVisible) {
          ctx.closePath();
          ctx.fill();
          ctx.stroke();
        }
      });

      ctx.restore();

      // Globe rim
      ctx.strokeStyle = "rgba(96, 165, 250, 0.35)";
      ctx.lineWidth = 1.4;
      ctx.beginPath();
      ctx.arc(cx, cy, R, 0, Math.PI * 2);
      ctx.stroke();

      // Draw 3D Sankey Arcs from East Asia -> USA
      const eaTotal = DATA.east_asia_total[currentIdx];
      renderedArcs = [];

      // Destination USA marker
      const usaP = project3D(USA_COORD[0], USA_COORD[1], 1.0);
      const usaS = toScreen(usaP, cx, cy, R);

      DATA.countries.forEach((c, cIdx) => {
        const val = c.values[currentIdx];
        const coord = COORDS[c.name];
        const origP = project3D(coord[0], coord[1], 1.0);
        const origS = toScreen(origP, cx, cy, R);

        // Draw origin dot even if 0
        if (origP.z > 0) {
          ctx.fillStyle = val > 0 ? c.color : "rgba(148,163,184,0.45)";
          ctx.beginPath();
          ctx.arc(origS.sx, origS.sy, val > 0 ? 5 : 3, 0, Math.PI * 2);
          ctx.fill();
          ctx.strokeStyle = "#0f172a";
          ctx.lineWidth = 1.2;
          ctx.stroke();
        }

        if (val <= 0 || eaTotal <= 0) return;

        const ratio = val / eaTotal;
        const arcWidth = 2.0 + ratio * 22.0; // Line thickness represents proportion!
        const peakAlt = 1.18 + cIdx * 0.045;  // Slight altitude stagger to avoid z-overlap

        const steps = 42;
        const pts = [];
        for (let i = 0; i <= steps; i++) {
          const t = i / steps;
          const [lon, lat] = slerpLonLat(coord, USA_COORD, t);
          const alt = 1.0 + (peakAlt - 1.0) * Math.sin(t * Math.PI);
          const p3 = project3D(lon, lat, alt);
          const sc = toScreen(p3, cx, cy, R);
          pts.push({ ...sc, t });
        }

        // Glow + core ribbon
        const isHovered = hoverHit && hoverHit.name === c.name;
        ctx.save();
        ctx.lineCap = "round";
        ctx.lineJoin = "round";

        // Draw only segments in front of or near front of globe
        for (let i = 0; i < pts.length - 1; i++) {
          const a = pts[i], b = pts[i + 1];
          if (a.z < -0.18 && b.z < -0.18) continue;
          const alpha = isHovered ? 0.95 : 0.72;
          ctx.strokeStyle = c.color;
          ctx.globalAlpha = alpha;
          ctx.lineWidth = isHovered ? arcWidth + 2.5 : arcWidth;
          ctx.beginPath();
          ctx.moveTo(a.sx, a.sy);
          ctx.lineTo(b.sx, b.sy);
          ctx.stroke();
        }

        // Animated flowing pulse along arc
        const pulseT = (animPhase + cIdx * 0.17) % 1;
        const pIdx = Math.min(steps - 1, Math.floor(pulseT * steps));
        const pp = pts[pIdx];
        if (pp && pp.z > -0.1) {
          ctx.globalAlpha = 0.95;
          ctx.fillStyle = "#ffffff";
          ctx.beginPath();
          ctx.arc(pp.sx, pp.sy, Math.max(2.5, arcWidth * 0.35), 0, Math.PI * 2);
          ctx.fill();
        }
        ctx.restore();

        renderedArcs.push({
          name: c.name,
          color: c.color,
          val,
          pct: ratio * 100,
          width: arcWidth,
          pts
        });
      });

      // Draw USA destination node & label
      if (usaP.z > 0) {
        ctx.fillStyle = "#f8fafc";
        ctx.strokeStyle = "#3b82f6";
        ctx.lineWidth = 3;
        ctx.beginPath();
        ctx.arc(usaS.sx, usaS.sy, 7.5, 0, Math.PI * 2);
        ctx.fill();
        ctx.stroke();

        ctx.font = "bold 13px 'Microsoft JhengHei', sans-serif";
        ctx.fillStyle = "#ffffff";
        ctx.textAlign = "left";
        ctx.fillText("美國 (USA)", usaS.sx + 12, usaS.sy + 4);
      }

      // Origin labels (drawn last so they stay legible)
      ctx.font = "bold 11.5px 'Microsoft JhengHei', sans-serif";
      ctx.textAlign = "right";
      DATA.countries.forEach(c => {
        const coord = COORDS[c.name];
        const p = project3D(coord[0], coord[1], 1.0);
        if (p.z > 0.05) {
          const s = toScreen(p, cx, cy, R);
          const shortName = c.name.replace(" (含南北韓)", "");
          ctx.fillStyle = "rgba(15, 23, 42, 0.78)";
          const w = ctx.measureText(shortName).width + 8;
          ctx.fillRect(s.sx - w - 8, s.sy - 9, w, 16);
          ctx.fillStyle = "#f8fafc";
          ctx.fillText(shortName, s.sx - 12, s.sy + 3);
        }
      });
    }

    function animate() {
      animPhase = (animPhase + 0.008) % 1;
      drawGlobe();
      requestAnimationFrame(animate);
    }

    // Mouse / touch interaction for 3D rotation, zoom, and arc hover tooltip
    canvas.addEventListener("mousedown", e => {
      dragging = true;
      lastX = e.clientX;
      lastY = e.clientY;
    });

    window.addEventListener("mouseup", () => { dragging = false; });

    window.addEventListener("mousemove", e => {
      if (dragging) {
        const dx = e.clientX - lastX;
        const dy = e.clientY - lastY;
        lastX = e.clientX;
        lastY = e.clientY;
        yaw -= dx * 0.006;
        pitch = Math.max(-1.35, Math.min(1.35, pitch + dy * 0.006));
      }
    });

    canvas.addEventListener("mousemove", e => {
      if (dragging) {
        document.getElementById("tooltip").style.display = "none";
        return;
      }
      const rect = canvas.getBoundingClientRect();
      const mx = e.clientX - rect.left;
      const my = e.clientY - rect.top;

      let best = null;
      let bestDist = Infinity;
      for (const arc of renderedArcs) {
        for (const pt of arc.pts) {
          if (pt.z < -0.1) continue;
          const d = Math.hypot(mx - pt.sx, my - pt.sy);
          if (d < Math.max(10, arc.width * 0.7) && d < bestDist) {
            bestDist = d;
            best = arc;
          }
        }
      }

      hoverHit = best;
      const tip = document.getElementById("tooltip");
      if (best) {
        const period = DATA.periods[currentIdx];
        const eaTotal = DATA.east_asia_total[currentIdx];
        const allTotal = DATA.all_total[currentIdx];
        const shareAll = allTotal > 0 ? ((best.val / allTotal) * 100).toFixed(2) : "0.00";
        tip.innerHTML = `
          <div style="font-weight:700;margin-bottom:4px;">${period}｜${best.name} → 美國</div>
          <div>移入人數：<strong>${fmt(best.val)} 人</strong></div>
          <div>佔東亞移民比例：<strong>${fmtPct(best.pct)}</strong>（東亞總和 ${fmt(eaTotal)} 人）</div>
          <div style="color:#94a3b8;font-size:0.78rem;margin-top:3px;">佔全體美國移民：${shareAll}%</div>
        `;
        tip.style.display = "block";
        tip.style.left = (e.clientX + 14) + "px";
        tip.style.top = (e.clientY + 14) + "px";
      } else {
        tip.style.display = "none";
      }
    });

    canvas.addEventListener("mouseleave", () => {
      hoverHit = null;
      document.getElementById("tooltip").style.display = "none";
    });

    canvas.addEventListener("wheel", e => {
      e.preventDefault();
      zoom = Math.max(0.75, Math.min(2.2, zoom - e.deltaY * 0.0008));
    }, { passive: false });

    document.getElementById("resetViewBtn").addEventListener("click", () => {
      yaw = DEFAULT_YAW;
      pitch = DEFAULT_PITCH;
      zoom = 1.05;
    });

    function setPeriod(idx) {
      currentIdx = (idx + DATA.periods.length) % DATA.periods.length;
      updateHUD();
    }

    function restartTimer() {
      if (timerId) {
        clearInterval(timerId);
        timerId = null;
      }
      if (isPlaying) {
        timerId = setInterval(() => {
          setPeriod(currentIdx + 1);
        }, intervalMs);
      }
    }

    document.getElementById("playPauseBtn").addEventListener("click", () => {
      isPlaying = !isPlaying;
      updateHUD();
      restartTimer();
    });

    document.getElementById("prevBtn").addEventListener("click", () => {
      setPeriod(currentIdx - 1);
      restartTimer();
    });

    document.getElementById("nextBtn").addEventListener("click", () => {
      setPeriod(currentIdx + 1);
      restartTimer();
    });

    document.getElementById("periodSlider").addEventListener("input", e => {
      setPeriod(Number(e.target.value));
      restartTimer();
    });

    document.getElementById("speedSelect").addEventListener("change", e => {
      intervalMs = Number(e.target.value);
      restartTimer();
    });

    initTicks();
    updateHUD();
    restartTimer();
    requestAnimationFrame(animate);
  </script>
</body>
</html>
"""


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    xlsx_path = base_dir / "東亞移民.xlsx"
    data = load_excel_data(xlsx_path)

    html = (
        HTML_3D_TEMPLATE
        .replace("__DATA_JSON__", json.dumps(data, ensure_ascii=False))
        .replace("__COORDS_JSON__", json.dumps(COORDS, ensure_ascii=False))
        .replace("__USA_COORD_JSON__", json.dumps(USA_COORD))
    )

    out_path = base_dir / "東亞移民3D地圖桑基圖.html"
    out_path.write_text(html, encoding="utf-8")
    print(f"已產生 3D 地圖桑基圖：{out_path}")


if __name__ == "__main__":
    main()
