"""Generate an animated, timeline-controlled Sankey diagram HTML from 東亞移民.xlsx."""

import json
from pathlib import Path

from build_east_asia_chart import load_excel_data


SANKEY_HTML = """<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>1820–2022 東亞各國移入美國流量變化｜動態桑基圖</title>
  <style>
    :root {
      --bg: #f8fafc;
      --card: #ffffff;
      --text: #0f172a;
      --muted: #475569;
      --border: #e2e8f0;
      --accent: #1d4ed8;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: "Microsoft JhengHei", "PingFang TC", "Noto Sans TC", system-ui, -apple-system, sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.5;
    }
    .container {
      max-width: 1200px;
      margin: 0 auto;
      padding: 24px 20px 36px;
    }
    header {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: flex-end;
      gap: 12px;
      margin-bottom: 18px;
    }
    h1 {
      margin: 0 0 4px;
      font-size: 1.55rem;
      font-weight: 700;
    }
    .subtitle {
      margin: 0;
      font-size: 0.92rem;
      color: var(--muted);
    }
    .period-banner {
      display: flex;
      align-items: center;
      gap: 14px;
      background: #1e3a5f;
      color: #ffffff;
      padding: 10px 18px;
      border-radius: 12px;
      box-shadow: 0 2px 6px rgba(15, 23, 42, 0.12);
    }
    .period-year {
      font-size: 1.35rem;
      font-weight: 800;
      letter-spacing: 0.02em;
    }
    .period-meta {
      font-size: 0.82rem;
      color: #cbd5e1;
      border-left: 1px solid rgba(255,255,255,0.22);
      padding-left: 12px;
    }
    .panel {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 18px 20px;
      box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
      margin-bottom: 18px;
    }
    .toolbar {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      margin-bottom: 10px;
    }
    .scale-group {
      display: inline-flex;
      background: #f1f5f9;
      padding: 4px;
      border-radius: 10px;
      gap: 4px;
    }
    .scale-btn {
      border: none;
      background: transparent;
      padding: 6px 12px;
      border-radius: 7px;
      font-size: 0.85rem;
      font-weight: 600;
      color: var(--muted);
      cursor: pointer;
      font-family: inherit;
    }
    .scale-btn.active {
      background: #ffffff;
      color: var(--accent);
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.12);
    }
    .legend {
      display: flex;
      flex-wrap: wrap;
      gap: 12px;
      font-size: 0.85rem;
      color: var(--muted);
    }
    .legend-item {
      display: inline-flex;
      align-items: center;
      gap: 6px;
    }
    .swatch {
      width: 12px;
      height: 12px;
      border-radius: 3px;
      display: inline-block;
    }
    .sankey-wrap {
      width: 100%;
      overflow-x: auto;
    }
    svg {
      display: block;
      width: 100%;
      min-width: 780px;
      height: auto;
    }
    .ribbon {
      transition: fill-opacity 0.15s ease;
      cursor: pointer;
    }
    .ribbon:hover {
      fill-opacity: 0.78 !important;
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
      border: 1px solid var(--border);
      background: #ffffff;
      color: var(--text);
      padding: 8px 14px;
      border-radius: 9px;
      font-size: 0.9rem;
      font-weight: 600;
      cursor: pointer;
      font-family: inherit;
      transition: all 0.15s ease;
    }
    .btn:hover {
      background: #f1f5f9;
    }
    .btn-primary {
      background: var(--accent);
      border-color: var(--accent);
      color: #ffffff;
      min-width: 108px;
      justify-content: center;
    }
    .btn-primary:hover {
      background: #1e40af;
    }
    .btn-primary.paused {
      background: #0f766e;
      border-color: #0f766e;
    }
    .btn-primary.paused:hover {
      background: #115e59;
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
      border: 1px solid var(--border);
      font-family: inherit;
      font-size: 0.85rem;
      background: #fff;
      color: var(--text);
    }
    .slider-wrap {
      display: flex;
      flex-direction: column;
      gap: 6px;
    }
    input[type="range"] {
      width: 100%;
      accent-color: var(--accent);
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
      transition: all 0.12s ease;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }
    .tick:hover {
      background: #e2e8f0;
      color: var(--text);
    }
    .tick.active {
      background: var(--accent);
      color: #ffffff;
      font-weight: 700;
    }
    .tooltip {
      position: fixed;
      pointer-events: none;
      background: rgba(15, 23, 42, 0.96);
      color: #f8fafc;
      padding: 10px 14px;
      border-radius: 9px;
      font-size: 0.84rem;
      box-shadow: 0 10px 25px rgba(0, 0, 0, 0.25);
      z-index: 1000;
      display: none;
      min-width: 220px;
    }
    footer {
      margin-top: 12px;
      padding-top: 12px;
      border-top: 1px solid var(--border);
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      gap: 8px;
      font-size: 0.88rem;
      color: var(--muted);
    }
    .source-badge {
      font-weight: 700;
      color: var(--text);
    }
  </style>
</head>
<body>
  <div class="container">
    <header>
      <div>
        <h1>1820–2022 財年東亞各國移入美國流量變化（桑基圖）</h1>
        <p class="subtitle">依 Table 2「最後居住國」統計，動態呈現各時期東亞國家／地區移入美國之流量與佔比結構</p>
      </div>
      <div class="period-banner">
        <div class="period-year" id="bannerPeriod">--</div>
        <div class="period-meta" id="bannerMeta">--</div>
      </div>
    </header>

    <section class="panel">
      <div class="toolbar">
        <div class="scale-group" role="group" aria-label="比例尺模式">
          <button class="scale-btn active" data-scale="normalized">當期結構比例（填滿畫布）</button>
          <button class="scale-btn" data-scale="absolute">歷史絕對流量（對齊歷年最高峰）</button>
        </div>
        <div class="legend" id="legend"></div>
      </div>

      <div class="sankey-wrap">
        <svg id="sankeySvg" viewBox="0 0 1060 440" aria-label="東亞各國移入美國桑基圖"></svg>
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
            <option value="2200">慢速 (0.5x)</option>
            <option value="1300" selected>標準 (1x)</option>
            <option value="700">快速 (2x)</option>
          </select>
        </div>
      </div>

      <div class="slider-wrap">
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

    let currentIdx = 0;
    let isPlaying = true;
    let scaleMode = "normalized"; // "normalized" | "absolute"
    let intervalMs = 1300;
    let timerId = null;

    const maxEATotal = Math.max(...DATA.east_asia_total, 1);
    const fmt = n => n.toLocaleString("en-US");
    const fmtPct = p => p.toFixed(1) + "%";

    function shortTick(p) {
      if (p.includes(" to ")) return p.split(" to ")[0];
      return p;
    }

    function initLegend() {
      document.getElementById("legend").innerHTML = DATA.countries.map(c =>
        `<span class="legend-item"><span class="swatch" style="background:${c.color}"></span>${c.name}</span>`
      ).join("");
    }

    function initTicks() {
      const el = document.getElementById("ticks");
      el.innerHTML = DATA.periods.map((p, i) =>
        `<div class="tick" data-idx="${i}" title="${p}">${shortTick(p)}</div>`
      ).join("");
      el.querySelectorAll(".tick").forEach(t => {
        t.addEventListener("click", () => {
          setPeriod(Number(t.getAttribute("data-idx")));
        });
      });
    }

    function updateControlsUI() {
      const p = DATA.periods[currentIdx];
      const ea = DATA.east_asia_total[currentIdx];
      const all = DATA.all_total[currentIdx];
      const share = all > 0 ? (ea / all) * 100 : 0;

      document.getElementById("bannerPeriod").textContent = p;
      document.getElementById("bannerMeta").innerHTML =
        `東亞移民總和：<strong>${fmt(ea)}</strong> 人<br>` +
        `全體美國移民：${fmt(all)} 人（東亞佔 ${fmtPct(share)}）`;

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

    function renderSankey() {
      const svg = document.getElementById("sankeySvg");
      const W = 1060, H = 440;
      const topPad = 28, bottomPad = 28;
      const availH = H - topPad - bottomPad;
      const leftX = 210, leftW = 24;
      const rightX = 810, rightW = 28;

      const eaTotal = DATA.east_asia_total[currentIdx];
      const allTotal = DATA.all_total[currentIdx];
      const countries = DATA.countries;

      // Determine total flow height
      const gap = 14;
      const activeCountries = countries.filter(c => c.values[currentIdx] > 0);
      const zeroCountries = countries.filter(c => c.values[currentIdx] === 0);
      const totalGap = Math.max(0, activeCountries.length - 1) * gap;

      let flowTotalH;
      if (scaleMode === "normalized") {
        flowTotalH = availH - totalGap;
      } else {
        flowTotalH = Math.max(24, (availH - totalGap) * (eaTotal / maxEATotal));
      }

      const startY = topPad + (availH - (flowTotalH + totalGap)) / 2;
      const rightStartY = topPad + (availH - flowTotalH) / 2;

      let svgParts = [];
      let curLeftY = startY;
      let curRightY = rightStartY;

      // Right destination node ("美國 LPR")
      svgParts.push(
        `<rect x="${rightX}" y="${rightStartY.toFixed(2)}" width="${rightW}" height="${flowTotalH.toFixed(2)}" rx="5" fill="#1e3a5f" />`
      );
      svgParts.push(
        `<text x="${rightX + rightW + 14}" y="${(rightStartY + flowTotalH / 2 - 8).toFixed(2)}" font-size="15" font-weight="700" fill="#0f172a">移入美國（東亞合計）</text>`
      );
      svgParts.push(
        `<text x="${rightX + rightW + 14}" y="${(rightStartY + flowTotalH / 2 + 14).toFixed(2)}" font-size="13" fill="#475569">${fmt(eaTotal)} 人（佔全體 ${fmtPct((eaTotal / allTotal) * 100)}）</text>`
      );

      // Active country nodes + ribbons
      activeCountries.forEach(c => {
        const val = c.values[currentIdx];
        const ratio = eaTotal > 0 ? val / eaTotal : 0;
        const h = Math.max(2.5, flowTotalH * ratio);

        const ly0 = curLeftY;
        const ly1 = ly0 + h;
        const ry0 = curRightY;
        const ry1 = ry0 + h;

        const x0 = leftX + leftW;
        const x1 = rightX;
        const cx = (x0 + x1) / 2;

        // Smooth cubic Bezier ribbon
        const pathD = [
          `M ${x0} ${ly0.toFixed(2)}`,
          `C ${cx} ${ly0.toFixed(2)}, ${cx} ${ry0.toFixed(2)}, ${x1} ${ry0.toFixed(2)}`,
          `L ${x1} ${ry1.toFixed(2)}`,
          `C ${cx} ${ry1.toFixed(2)}, ${cx} ${ly1.toFixed(2)}, ${x0} ${ly1.toFixed(2)}`,
          `Z`
        ].join(" ");

        svgParts.push(
          `<path class="ribbon" d="${pathD}" fill="${c.color}" fill-opacity="0.52" data-country="${c.name}" data-val="${val}" data-pct="${(ratio * 100).toFixed(1)}" />`
        );

        // Left node bar
        svgParts.push(
          `<rect x="${leftX}" y="${ly0.toFixed(2)}" width="${leftW}" height="${h.toFixed(2)}" rx="4" fill="${c.color}" />`
        );

        // Left node label (only if tall enough, otherwise stagger safely)
        const midY = ly0 + h / 2;
        svgParts.push(
          `<text x="${leftX - 12}" y="${(midY + 4).toFixed(2)}" text-anchor="end" font-size="13" font-weight="700" fill="#0f172a">${c.name}</text>`
        );
        if (h >= 22) {
          svgParts.push(
            `<text x="${leftX + leftW + 10}" y="${(midY + 4).toFixed(2)}" font-size="11.5" font-weight="600" fill="#1e293b">${fmt(val)} 人 (${fmtPct(ratio * 100)})</text>`
          );
        }

        curLeftY = ly1 + gap;
        curRightY = ry1;
      });

      // Zero-flow countries note at bottom-left so user knows which ones had 0 in early decades
      if (zeroCountries.length > 0) {
        const names = zeroCountries.map(c => c.name).join("、");
        svgParts.push(
          `<text x="16" y="${H - 6}" font-size="11.5" fill="#64748b">該時期流量為 0 人：${names}</text>`
        );
      }

      svg.innerHTML = svgParts.join("");
      attachRibbonTooltip();
    }

    function attachRibbonTooltip() {
      const tip = document.getElementById("tooltip");
      const period = DATA.periods[currentIdx];
      const eaTotal = DATA.east_asia_total[currentIdx];
      const allTotal = DATA.all_total[currentIdx];

      document.querySelectorAll(".ribbon").forEach(path => {
        path.addEventListener("mousemove", e => {
          const name = path.getAttribute("data-country");
          const val = Number(path.getAttribute("data-val"));
          const pct = path.getAttribute("data-pct");
          const shareAll = allTotal > 0 ? ((val / allTotal) * 100).toFixed(2) : "0.00";

          tip.innerHTML = `
            <div style="font-weight:700;margin-bottom:4px;">${period}｜${name} → 美國</div>
            <div>移入人數：<strong>${fmt(val)} 人</strong></div>
            <div>佔東亞移民比例：<strong>${pct}%</strong>（東亞總和 ${fmt(eaTotal)} 人）</div>
            <div style="color:#cbd5e1;font-size:0.78rem;margin-top:3px;">佔全體美國移民：${shareAll}%</div>
          `;
          tip.style.display = "block";
          tip.style.left = (e.clientX + 14) + "px";
          tip.style.top = (e.clientY + 14) + "px";
        });
        path.addEventListener("mouseleave", () => {
          tip.style.display = "none";
        });
      });
    }

    function setPeriod(idx) {
      currentIdx = (idx + DATA.periods.length) % DATA.periods.length;
      updateControlsUI();
      renderSankey();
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
      updateControlsUI();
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

    document.querySelectorAll(".scale-btn").forEach(btn => {
      btn.addEventListener("click", () => {
        document.querySelectorAll(".scale-btn").forEach(b => b.classList.remove("active"));
        btn.classList.add("active");
        scaleMode = btn.getAttribute("data-scale");
        renderSankey();
      });
    });

    initLegend();
    initTicks();
    updateControlsUI();
    renderSankey();
    restartTimer();
  </script>
</body>
</html>
"""


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    xlsx_path = base_dir / "東亞移民.xlsx"
    data = load_excel_data(xlsx_path)

    html = SANKEY_HTML.replace("__DATA_JSON__", json.dumps(data, ensure_ascii=False))
    out_path = base_dir / "東亞移民桑基圖.html"
    out_path.write_text(html, encoding="utf-8")
    print(f"已產生桑基圖：{out_path}")


if __name__ == "__main__":
    main()
