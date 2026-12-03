"""Read 東亞移民.xlsx and generate an interactive 100% stacked bar chart HTML page."""

import json
from pathlib import Path
import openpyxl


COLORS = {
    "China": "#2563EB",
    "Hong Kong": "#0D9488",
    "Japan": "#F59E0B",
    "Korea (含南北韓)": "#E11D48",
    "Taiwan": "#7C3AED",
}


def load_excel_data(xlsx_path: Path) -> dict:
    """Read country series and totals from 東亞移民.xlsx."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    ws = wb["東亞移民"]

    headers = [ws.cell(1, c).value for c in range(2, ws.max_column + 1)]
    countries = []
    all_total = []

    for r in range(2, ws.max_row + 1):
        label = str(ws.cell(r, 1).value).strip()
        vals = [ws.cell(r, c).value for c in range(2, ws.max_column + 1)]
        if label == "東亞移民總和":
            continue
        elif label == "全體移民總和":
            all_total = [int(v) for v in vals]
        else:
            countries.append(
                {
                    "name": label,
                    "color": COLORS.get(label, "#64748B"),
                    "values": [int(v) for v in vals],
                }
            )

    ea_total = [
        sum(c["values"][i] for c in countries)
        for i in range(len(headers))
    ]

    return {
        "periods": headers,
        "countries": countries,
        "east_asia_total": ea_total,
        "all_total": all_total,
    }


HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>1820–2022 美國東亞移民結構比例｜堆疊長條圖</title>
  <style>
    :root {
      --bg: #f8fafc;
      --card: #ffffff;
      --text: #0f172a;
      --muted: #475569;
      --border: #e2e8f0;
      --accent: #1e40af;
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
      max-width: 1280px;
      margin: 0 auto;
      padding: 28px 20px 40px;
    }
    header {
      margin-bottom: 20px;
    }
    h1 {
      margin: 0 0 6px;
      font-size: 1.65rem;
      font-weight: 700;
      color: #0f172a;
    }
    .subtitle {
      margin: 0;
      color: var(--muted);
      font-size: 0.95rem;
    }
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
      gap: 14px;
      margin: 18px 0 22px;
    }
    .kpi-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 14px 16px;
      box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
    }
    .kpi-label {
      font-size: 0.82rem;
      color: var(--muted);
      margin-bottom: 4px;
    }
    .kpi-value {
      font-size: 1.35rem;
      font-weight: 700;
      color: var(--text);
    }
    .kpi-sub {
      font-size: 0.8rem;
      color: var(--muted);
      margin-top: 2px;
    }
    .panel {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 20px 22px;
      box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
      margin-bottom: 22px;
    }
    .controls {
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      margin-bottom: 14px;
    }
    .mode-group {
      display: inline-flex;
      background: #f1f5f9;
      padding: 4px;
      border-radius: 10px;
      gap: 4px;
    }
    .mode-btn {
      border: none;
      background: transparent;
      padding: 7px 14px;
      border-radius: 7px;
      font-size: 0.88rem;
      font-weight: 600;
      color: var(--muted);
      cursor: pointer;
      font-family: inherit;
      transition: all 0.15s ease;
    }
    .mode-btn.active {
      background: #ffffff;
      color: var(--accent);
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.12);
    }
    .legend {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      align-items: center;
    }
    .legend-item {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 0.88rem;
      padding: 5px 10px;
      border-radius: 999px;
      border: 1px solid var(--border);
      background: #fff;
      cursor: pointer;
      user-select: none;
      transition: opacity 0.15s ease, background 0.15s ease;
    }
    .legend-item.off {
      opacity: 0.4;
      background: #f8fafc;
    }
    .swatch {
      width: 12px;
      height: 12px;
      border-radius: 3px;
      display: inline-block;
    }
    .chart-wrap {
      position: relative;
      width: 100%;
      overflow-x: auto;
    }
    svg {
      display: block;
      width: 100%;
      min-width: 920px;
      height: auto;
    }
    .bar-seg {
      transition: opacity 0.12s ease;
      cursor: pointer;
    }
    .bar-seg:hover {
      opacity: 0.85;
      stroke: #0f172a;
      stroke-width: 1.2px;
    }
    .tooltip {
      position: fixed;
      pointer-events: none;
      background: rgba(15, 23, 42, 0.96);
      color: #f8fafc;
      padding: 12px 14px;
      border-radius: 10px;
      font-size: 0.84rem;
      box-shadow: 0 10px 25px rgba(0, 0, 0, 0.25);
      z-index: 1000;
      min-width: 245px;
      display: none;
    }
    .tooltip-title {
      font-weight: 700;
      font-size: 0.92rem;
      margin-bottom: 6px;
      padding-bottom: 5px;
      border-bottom: 1px solid rgba(255, 255, 255, 0.15);
    }
    .tooltip-row {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 14px;
      margin: 3px 0;
    }
    .tooltip-row.highlight {
      font-weight: 700;
      color: #fde68a;
    }
    .tooltip-name {
      display: inline-flex;
      align-items: center;
      gap: 6px;
    }
    .tooltip-footer {
      margin-top: 7px;
      padding-top: 6px;
      border-top: 1px solid rgba(255, 255, 255, 0.15);
      font-size: 0.79rem;
      color: #cbd5e1;
    }
    .table-wrap {
      overflow-x: auto;
      margin-top: 8px;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.84rem;
      white-space: nowrap;
    }
    th, td {
      border: 1px solid var(--border);
      padding: 7px 10px;
      text-align: right;
    }
    th:first-child, td:first-child {
      text-align: left;
      position: sticky;
      left: 0;
      background: #fff;
      font-weight: 600;
      z-index: 1;
    }
    thead th {
      background: #1e3a5f;
      color: #fff;
      text-align: center;
    }
    thead th:first-child {
      background: #1e3a5f;
      text-align: left;
      z-index: 2;
    }
    tr.summary-ea td {
      background: #eff6ff;
      font-weight: 700;
    }
    tr.summary-ea td:first-child {
      background: #eff6ff;
    }
    tr.summary-all td {
      background: #f1f5f9;
      font-weight: 700;
    }
    tr.summary-all td:first-child {
      background: #f1f5f9;
    }
    footer {
      margin-top: 18px;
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
      <h1>1820–2022 財年東亞各國移民至美國比例變化（Table 2 最後居住國）</h1>
      <p class="subtitle">依美國取得合法永久居留權（LPR）人數統計，比較中國、香港、日本、韓國（含南北韓）與台灣在各時間段佔東亞移民之比例</p>
    </header>

    <section class="kpi-grid" id="kpiGrid"></section>

    <section class="panel">
      <div class="controls">
        <div class="mode-group" role="group" aria-label="圖表模式">
          <button class="mode-btn active" data-mode="percent">比例模式（100% 堆疊）</button>
          <button class="mode-btn" data-mode="count">人數模式（實際人數堆疊）</button>
        </div>
        <div class="legend" id="legend"></div>
      </div>

      <div class="chart-wrap">
        <svg id="chartSvg" viewBox="0 0 1160 500" aria-label="東亞各國移民比例堆疊長條圖"></svg>
      </div>
    </section>

    <section class="panel">
      <div class="controls" style="margin-bottom: 8px;">
        <strong>各時間段詳細數據表（人數與佔東亞比例）</strong>
        <span style="font-size: 0.82rem; color: var(--muted);">提示：點擊上方圖例可篩選顯示國家，比例會即時重新計算</span>
      </div>
      <div class="table-wrap" id="tableWrap"></div>
    </section>

    <footer>
      <span class="source-badge">資料來源：美國國土安全部移民統計年鑑 2022</span>
      <span>註：Table 2 1906 年以前為原籍國、1906 年起為最後居住國；Korea 含南韓與北韓；1976 財年含 15 個月。</span>
    </footer>
  </div>

  <div class="tooltip" id="tooltip"></div>

  <script>
    const DATA = __DATA_JSON__;

    let mode = "percent"; // "percent" | "count"
    const activeSet = new Set(DATA.countries.map(c => c.name));

    const fmt = n => n.toLocaleString("en-US");
    const fmtPct = p => p.toFixed(1) + "%";

    function renderKPIs() {
      const lastIdx = DATA.periods.length - 1;
      const totalEA2022 = DATA.east_asia_total[lastIdx];
      const totalAll2022 = DATA.all_total[lastIdx];
      const share2022 = (totalEA2022 / totalAll2022) * 100;
      const cumEA = DATA.east_asia_total.reduce((a, b) => a + b, 0);

      let topCountry = null;
      let topVal = -1;
      for (const c of DATA.countries) {
        if (c.values[lastIdx] > topVal) {
          topVal = c.values[lastIdx];
          topCountry = c.name;
        }
      }
      const topShare = (topVal / totalEA2022) * 100;

      const cards = [
        {
          label: "2022 財年東亞移民總和",
          value: fmt(totalEA2022) + " 人",
          sub: "佔全體美國新移民 " + fmtPct(share2022)
        },
        {
          label: "2022 財年全體移民總和",
          value: fmt(totalAll2022) + " 人",
          sub: "Table 2 全體取得 LPR 人數"
        },
        {
          label: "2022 財年東亞最大來源地",
          value: topCountry,
          sub: fmt(topVal) + " 人（佔東亞 " + fmtPct(topShare) + "）"
        },
        {
          label: "1820–2022 累計東亞移民",
          value: fmt(cumEA) + " 人",
          sub: "涵蓋 23 個統計時間段"
        }
      ];

      document.getElementById("kpiGrid").innerHTML = cards.map(c => `
        <div class="kpi-card">
          <div class="kpi-label">${c.label}</div>
          <div class="kpi-value">${c.value}</div>
          <div class="kpi-sub">${c.sub}</div>
        </div>
      `).join("");
    }

    function renderLegend() {
      const el = document.getElementById("legend");
      el.innerHTML = "";
      for (const c of DATA.countries) {
        const item = document.createElement("div");
        item.className = "legend-item" + (activeSet.has(c.name) ? "" : " off");
        item.innerHTML = `<span class="swatch" style="background:${c.color}"></span><span>${c.name}</span>`;
        item.onclick = () => {
          if (activeSet.has(c.name)) {
            if (activeSet.size === 1) return; // keep at least one active
            activeSet.delete(c.name);
          } else {
            activeSet.add(c.name);
          }
          renderLegend();
          renderChart();
        };
        el.appendChild(item);
      }
    }

    function renderChart() {
      const svg = document.getElementById("chartSvg");
      const W = 1160, H = 500;
      const margin = { top: 20, right: 24, bottom: 105, left: 72 };
      const plotW = W - margin.left - margin.right;
      const plotH = H - margin.top - margin.bottom;

      const visibleCountries = DATA.countries.filter(c => activeSet.has(c.name));
      const periods = DATA.periods;
      const n = periods.length;

      const periodSums = periods.map((_, i) =>
        visibleCountries.reduce((acc, c) => acc + c.values[i], 0)
      );
      const maxCount = Math.max(...periodSums, 1);

      const step = plotW / n;
      const barW = Math.max(14, step * 0.66);

      let parts = [];

      // Grid lines & Y-axis labels
      if (mode === "percent") {
        for (let pct = 0; pct <= 100; pct += 20) {
          const y = margin.top + plotH * (1 - pct / 100);
          parts.push(`<line x1="${margin.left}" y1="${y}" x2="${W - margin.right}" y2="${y}" stroke="#e2e8f0" stroke-width="1"/>`);
          parts.push(`<text x="${margin.left - 10}" y="${y + 4}" text-anchor="end" font-size="12" fill="#475569">${pct}%</text>`);
        }
      } else {
        const ticks = 5;
        for (let t = 0; t <= ticks; t++) {
          const val = Math.round((maxCount * t) / ticks);
          const y = margin.top + plotH * (1 - t / ticks);
          parts.push(`<line x1="${margin.left}" y1="${y}" x2="${W - margin.right}" y2="${y}" stroke="#e2e8f0" stroke-width="1"/>`);
          parts.push(`<text x="${margin.left - 10}" y="${y + 4}" text-anchor="end" font-size="11.5" fill="#475569">${fmt(val)}</text>`);
        }
      }

      // Bars
      periods.forEach((p, idx) => {
        const x = margin.left + idx * step + (step - barW) / 2;
        const pSum = periodSums[idx];
        let cumVal = 0;

        visibleCountries.forEach(c => {
          const v = c.values[idx];
          if (v <= 0 || pSum <= 0) return;

          const startRatio = mode === "percent" ? cumVal / pSum : cumVal / maxCount;
          const segRatio = mode === "percent" ? v / pSum : v / maxCount;
          cumVal += v;

          const yBottom = margin.top + plotH * (1 - startRatio);
          const h = plotH * segRatio;
          const yTop = yBottom - h;
          const pct = (v / pSum) * 100;

          parts.push(
            `<rect class="bar-seg" x="${x.toFixed(2)}" y="${yTop.toFixed(2)}" width="${barW.toFixed(2)}" height="${Math.max(h, 0.8).toFixed(2)}" fill="${c.color}" data-period="${idx}" data-country="${c.name}" />`
          );

          // Inline percentage label when segment is tall enough
          if (mode === "percent" && h >= 20) {
            parts.push(
              `<text x="${(x + barW / 2).toFixed(2)}" y="${(yTop + h / 2 + 4).toFixed(2)}" text-anchor="middle" font-size="10" font-weight="600" fill="#ffffff" pointer-events="none">${pct.toFixed(0)}%</text>`
            );
          }
        });

        // X-axis label
        const lx = x + barW / 2;
        const ly = margin.top + plotH + 12;
        parts.push(
          `<text x="${lx.toFixed(2)}" y="${ly}" transform="rotate(-42 ${lx.toFixed(2)} ${ly})" text-anchor="end" font-size="11.5" fill="#334155">${p}</text>`
        );
      });

      // Baseline
      parts.push(`<line x1="${margin.left}" y1="${margin.top + plotH}" x2="${W - margin.right}" y2="${margin.top + plotH}" stroke="#94a3b8" stroke-width="1.2"/>`);

      svg.innerHTML = parts.join("");
      attachTooltipEvents();
    }

    function attachTooltipEvents() {
      const tip = document.getElementById("tooltip");
      const visibleCountries = DATA.countries.filter(c => activeSet.has(c.name));

      document.querySelectorAll(".bar-seg").forEach(rect => {
        rect.addEventListener("mousemove", e => {
          const idx = Number(rect.getAttribute("data-period"));
          const hovered = rect.getAttribute("data-country");
          const period = DATA.periods[idx];
          const visSum = visibleCountries.reduce((acc, c) => acc + c.values[idx], 0);
          const eaTotal = DATA.east_asia_total[idx];
          const allTotal = DATA.all_total[idx];
          const eaShareOfAll = (eaTotal / allTotal) * 100;

          const rowsHtml = [...visibleCountries].reverse().map(c => {
            const val = c.values[idx];
            const pct = visSum > 0 ? (val / visSum) * 100 : 0;
            const hl = c.name === hovered ? " highlight" : "";
            return `
              <div class="tooltip-row${hl}">
                <span class="tooltip-name"><span class="swatch" style="background:${c.color}"></span>${c.name}</span>
                <span>${fmtPct(pct)}（${fmt(val)} 人）</span>
              </div>
            `;
          }).join("");

          tip.innerHTML = `
            <div class="tooltip-title">${period}</div>
            ${rowsHtml}
            <div class="tooltip-footer">
              <div>東亞移民總和：<strong>${fmt(eaTotal)} 人</strong></div>
              <div>全體移民總和：${fmt(allTotal)} 人（東亞佔 ${fmtPct(eaShareOfAll)}）</div>
            </div>
          `;
          tip.style.display = "block";

          const pad = 16;
          let left = e.clientX + pad;
          let top = e.clientY + pad;
          const rectBox = tip.getBoundingClientRect();
          if (left + rectBox.width > window.innerWidth - 10) {
            left = e.clientX - rectBox.width - pad;
          }
          if (top + rectBox.height > window.innerHeight - 10) {
            top = e.clientY - rectBox.height - pad;
          }
          tip.style.left = left + "px";
          tip.style.top = top + "px";
        });

        rect.addEventListener("mouseleave", () => {
          tip.style.display = "none";
        });
      });
    }

    function renderTable() {
      const ths = `<th>最後居住國 / 時間段</th>` + DATA.periods.map(p => `<th>${p}</th>`).join("");
      const countryRows = DATA.countries.map(c => {
        const tds = c.values.map((v, i) => {
          const ea = DATA.east_asia_total[i];
          const pct = ea > 0 ? ((v / ea) * 100).toFixed(1) + "%" : "0.0%";
          return `<td>${fmt(v)}<br><span style="color:#64748b;font-size:0.76rem;">(${pct})</span></td>`;
        }).join("");
        return `<tr><td><span class="swatch" style="background:${c.color};margin-right:6px;vertical-align:middle;"></span>${c.name}</td>${tds}</tr>`;
      }).join("");

      const eaRow = `<tr class="summary-ea"><td>東亞移民總和</td>` + DATA.east_asia_total.map((v, i) => {
        const share = ((v / DATA.all_total[i]) * 100).toFixed(1) + "%";
        return `<td>${fmt(v)}<br><span style="color:#1e40af;font-size:0.76rem;">(佔全體 ${share})</span></td>`;
      }).join("") + `</tr>`;

      const allRow = `<tr class="summary-all"><td>全體移民總和</td>` + DATA.all_total.map(v => `<td>${fmt(v)}</td>`).join("") + `</tr>`;

      document.getElementById("tableWrap").innerHTML = `
        <table>
          <thead><tr>${ths}</tr></thead>
          <tbody>${countryRows}${eaRow}${allRow}</tbody>
        </table>
      `;
    }

    document.querySelectorAll(".mode-btn").forEach(btn => {
      btn.addEventListener("click", () => {
        document.querySelectorAll(".mode-btn").forEach(b => b.classList.remove("active"));
        btn.classList.add("active");
        mode = btn.getAttribute("data-mode");
        renderChart();
      });
    });

    renderKPIs();
    renderLegend();
    renderChart();
    renderTable();
  </script>
</body>
</html>
"""


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    xlsx_path = base_dir / "東亞移民.xlsx"
    data = load_excel_data(xlsx_path)

    html = HTML_TEMPLATE.replace("__DATA_JSON__", json.dumps(data, ensure_ascii=False))

    out_html = base_dir / "東亞移民比例.html"
    out_index = base_dir / "index.html"
    out_html.write_text(html, encoding="utf-8")
    out_index.write_text(html, encoding="utf-8")
    print(f"已產生：{out_html}")
    print(f"已產生：{out_index}")


if __name__ == "__main__":
    main()
