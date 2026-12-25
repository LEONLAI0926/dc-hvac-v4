// Data Center HVAC V3 Full-Coupling Web Application
let APP_CFG = null;
let APP_RES = null;
let WEATHER_LIST = [];
let ACTIVE_TAB = "dashboard";
let ACTIVE_CS_IDX = 0;
let MONTHLY_METRIC = "pue"; // "pue" | "wue"
let PRIMARY_SCHEME_IDX = 1; // default Scheme 2 (lowest PUE/TCO)

const CHARTS = {};
let recalcTimer = null;

// ---------------- Helpers ----------------
const fmt = (v, d = 1) => {
  if (v === null || v === undefined || Number.isNaN(Number(v))) return "-";
  return Number(v).toLocaleString("zh-CN", { minimumFractionDigits: d, maximumFractionDigits: d });
};
const fmtPct = (v, d = 1) => `${(Number(v || 0) * 100).toFixed(d)}%`;

function showToast(text, spinning = true, autoHideMs = 0) {
  const el = document.getElementById("toast");
  document.getElementById("toastText").textContent = text;
  document.getElementById("toastSpinner").style.display = spinning ? "inline-block" : "none";
  el.classList.add("show");
  if (autoHideMs > 0) {
    setTimeout(() => el.classList.remove("show"), autoHideMs);
  }
}
function hideToast() {
  document.getElementById("toast").classList.remove("show");
}

function getChart(id) {
  const dom = document.getElementById(id);
  if (!dom) return null;
  if (!CHARTS[id]) {
    CHARTS[id] = echarts.init(dom);
  }
  return CHARTS[id];
}

function resizeVisibleCharts() {
  Object.values(CHARTS).forEach(ch => {
    try { ch.resize(); } catch (_) {}
  });
}
window.addEventListener("resize", resizeVisibleCharts);

// ---------------- API Calls ----------------
async function fetchDefaults(preset = "loudi_48") {
  showToast("正在加载全耦合引擎与实测气象数据...");
  const resp = await fetch(`/api/defaults?preset=${encodeURIComponent(preset)}`);
  const data = await resp.json();
  APP_CFG = data.config;
  WEATHER_LIST = data.weather_list;
  APP_RES = data.result;
  populateTopbar();
  renderAll();
  hideToast();
}

function scheduleRecalc(delay = 140) {
  clearTimeout(recalcTimer);
  recalcTimer = setTimeout(runCalculate, delay);
}

async function runCalculate() {
  try {
    showToast("正在执行六套 8760h 逐时全耦合重算...");
    const resp = await fetch("/api/calculate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(APP_CFG),
    });
    if (!resp.ok) {
      const err = await resp.json().catch(() => ({}));
      throw new Error(err.detail || "计算失败");
    }
    const data = await resp.json();
    APP_RES = data.result;
    renderAll();
    hideToast();
  } catch (e) {
    showToast("⚠ " + e.message, false, 3500);
  }
}

async function exportExcel(mode) {
  const isFull = mode === "full";
  const btn = document.getElementById(isFull ? "btnExportFull" : "btnExportQuick");
  btn.disabled = true;
  showToast(isFull ? "正在生成 17 表 V4 全耦合公式版 Excel（含 8760h 原生公式+SHU+IEC+总工提资，约需 35~50 秒）..." : "正在生成六方案比选与设备清单报表 (.xlsx)...");
  try {
    const resp = await fetch(`/api/export/excel?mode=${mode}`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(APP_CFG),
    });
    if (!resp.ok) {
      const err = await resp.json().catch(() => ({}));
      throw new Error(err.detail || "导出失败");
    }
    const blob = await resp.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const proj = (APP_CFG.project_name || "数据中心暖通评估").replace(/[\\/:*?"<>|]/g, "_");
    a.href = url;
    a.download = isFull ? `${proj}_V4全耦合公式版计算平台.xlsx` : `${proj}_六方案比选与设备清单报表V4.xlsx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    showToast("✓ Excel 已成功导出并开始下载！", false, 2800);
  } catch (e) {
    showToast("⚠ 导出失败: " + e.message, false, 4000);
  } finally {
    btn.disabled = false;
  }
}

// ---------------- Topbar ----------------
function populateTopbar() {
  document.getElementById("projectName").value = APP_CFG.project_name || "";
  const sel = document.getElementById("weatherSelect");
  sel.innerHTML = WEATHER_LIST.map(w =>
    `<option value="${w.id}" ${w.id === APP_CFG.weather_id ? "selected" : ""}>${w.name} (${w.altitude}m)</option>`
  ).join("");
  const lrPct = Math.round(APP_CFG.params.it_load_ratio * 100);
  document.getElementById("itLoadRange").value = lrPct;
  document.getElementById("itLoadLabel").textContent = `${lrPct}%`;
  const sbSel = document.getElementById("standbyModeSel");
  if (sbSel) sbSel.value = APP_CFG.params.standby_mode || "冷备运行(N台满载)";
}

// ---------------- Master Render ----------------
function renderAll() {
  if (!APP_RES) return;
  const sum = APP_RES.loads.summary;
  const badge = document.getElementById("topTerminalBadge");
  badge.textContent = sum.status_text;
  badge.className = "badge " + (sum.all_ok ? "badge-ok" : "badge-warn");

  renderDashboard();
  renderLoadsTab();
  renderColdSourceTab();
  renderChiefTab();
  renderHourlyTab();
  renderCopDbTab();
  setTimeout(resizeVisibleCharts, 40);
}

// ---------------- TAB 00: Dashboard ----------------
function renderDashboard() {
  const s = APP_RES.loads.summary;
  const w = APP_RES.weather;
  const schemes = APP_RES.schemes;
  const bestPue = schemes.reduce((a, b) => a.kpis.pue < b.kpis.pue ? a : b);
  const bestWue = schemes.reduce((a, b) => a.kpis.wue_raw < b.kpis.wue_raw ? a : b);
  const bestTco = schemes.reduce((a, b) => a.kpis.tco_wan < b.kpis.tco_wan ? a : b);
  const tcoY = APP_CFG.params.tco_years;

  document.getElementById("thTco").innerHTML = `${tcoY}年TCO<br/>(万元)`;
  document.getElementById("weatherMetaLabel").textContent =
    `${w.name} (${w.altitude}m) | 干球 ${w.min_tdb}~${w.max_tdb}℃ | 最高湿球 ${w.max_twb}℃ | 模式：${s.standby_mode || "冷备"}(均载${Math.round((s.eff_unit_lr || 1) * 100)}%)`;

  document.getElementById("kpiStrip").innerHTML = `
    <div class="kpi-card">
      <div class="kpi-title">当前运行 IT / 液冷机柜整柜IT占比</div>
      <div class="kpi-val">${fmt(s.it_running / 1000, 2)} <span style="font-size:13px;font-weight:600;">MW</span> <span style="font-size:13px;color:var(--teal-600);">(${fmtPct(s.liq_ratio)})</span></div>
      <div class="kpi-sub">液冷整柜 ${fmt(s.it_liq_rack || 0, 0)} kW | 液冷散热占IT <strong>${fmtPct(s.liq_heat_ratio ?? s.liq_ratio)}</strong> · 占暖通 <strong>${fmtPct(s.liq_hvac_ratio ?? 0)}</strong></div>
    </div>
    <div class="kpi-card blue">
      <div class="kpi-title">全楼 100% 设计总冷负荷</div>
      <div class="kpi-val">${fmt(s.q_bldg_design, 0)} <span style="font-size:13px;font-weight:600;">kW</span></div>
      <div class="kpi-sub">风冷 ${fmt(s.q_wind_design, 0)} kW + 液冷 ${fmt(s.q_liq_design, 0)} kW</div>
    </div>
    <div class="kpi-card teal">
      <div class="kpi-title">六方案最优全年加权 PUE</div>
      <div class="kpi-val" style="color:var(--teal-600);">${bestPue.kpis.pue.toFixed(4)}</div>
      <div class="kpi-sub">★ ${bestPue.name.split("：")[1]} (CLF ${bestPue.kpis.clf.toFixed(4)})</div>
    </div>
    <div class="kpi-card emerald">
      <div class="kpi-title">六方案最低全年原水 WUE</div>
      <div class="kpi-val" style="color:#059669;">${bestWue.kpis.wue_raw.toFixed(4)} <span style="font-size:12px;">L/kWh</span></div>
      <div class="kpi-sub">◆ ${bestWue.name.split("：")[1]} (${fmt(bestWue.kpis.raw_water_wan_m3, 1)}万m³/年)</div>
    </div>
    <div class="kpi-card amber">
      <div class="kpi-title">最优 ${tcoY} 年综合 TCO (CAPEX+OPEX)</div>
      <div class="kpi-val" style="color:#b45309;">${fmt(bestTco.kpis.tco_wan / 10000, 2)} <span style="font-size:13px;">亿元</span></div>
      <div class="kpi-sub">★ ${bestTco.name.split("：")[1]} (${fmt(bestTco.kpis.tco_wan, 0)} 万元)</div>
    </div>
  `;

  // Comparison Matrix Table
  const tbody = document.querySelector("#compTable tbody");
  tbody.innerHTML = schemes.map(sc => {
    const k = sc.kpis;
    const awardsHtml = k.awards.map(a => `<span class="badge badge-award">${a}</span>`).join("");
    return `
      <tr>
        <td class="left"><strong>${sc.name}</strong></td>
        <td class="left" style="color:var(--muted);">${sc.arch}</td>
        <td class="hl-cell">${k.pue.toFixed(4)}</td>
        <td class="center">${k.pue_max.toFixed(3)} / ${k.pue_min.toFixed(3)}</td>
        <td>${k.clf.toFixed(4)}</td>
        <td class="hl-cell">${k.wue_raw.toFixed(4)}</td>
        <td>${k.wue_net.toFixed(4)}</td>
        <td>${fmt(k.total_gwh, 2)}</td>
        <td>${fmt(k.raw_water_wan_m3, 2)}</td>
        <td>${fmt(k.max_12h_water ?? k.tank_12h_m3, 1)}</td>
        <td>${fmt(k.opex_wan, 1)}</td>
        <td>${fmt(k.capex_total_wan, 1)}</td>
        <td class="hl-cell">${fmt(k.tco_wan, 1)}</td>
        <td class="center">${awardsHtml || '<span style="color:#94a3b8;">-</span>'}</td>
      </tr>
    `;
  }).join("");

  // Primary Scheme Breakdown
  const psc = schemes[PRIMARY_SCHEME_IDX] || schemes[1];
  const pk = psc.kpis;
  document.getElementById("primaryCarbonBadge").textContent = `年碳排放 ${fmt(pk.carbon_t, 0)} tCO₂`;

  const bTbody = document.querySelector("#breakdownTable tbody");
  bTbody.innerHTML = psc.breakdown.map(b => `
    <tr>
      <td class="left">${b.label}</td>
      <td>${fmt(b.mwh, 1)}</td>
      <td>${fmt(b.avg_kw, 1)}</td>
      <td>${fmtPct(b.share)}</td>
      <td><strong>${b.pue_delta.toFixed(4)}</strong></td>
    </tr>
  `).join("") + `
    <tr class="total-row">
      <td class="left">★ 合计 / 全年加权 PUE</td>
      <td>${fmt(pk.total_gwh * 1000, 1)}</td>
      <td>${fmt(pk.total_gwh * 1000000 / 8760, 1)}</td>
      <td>100.0%</td>
      <td>${pk.pue.toFixed(4)}</td>
    </tr>
  `;

  const fa = APP_RES.fresh_air;
  const ecoRows = [
    ["全年末端净耗水 / 净水WUE", fmt(pk.net_water_wan_m3 * 10000, 1), "m³/年", `末端净水 WUE = ${pk.wue_net.toFixed(4)} L/kWh`],
    ["水处理再生反洗自耗水", fmt(pk.wt_self_water_wan_m3 * 10000, 1), "m³/年", `占总原水 ${fmtPct(pk.raw_water_wan_m3 > 0 ? pk.wt_self_water_wan_m3 / pk.raw_water_wan_m3 : 0)}`],
    ["★ 全年市政原水总耗水 / WUE", fmt(pk.raw_water_wan_m3 * 10000, 1), "m³/年", `原水 WUE = ${pk.wue_raw.toFixed(4)} L/kWh`],
    ["最大时 / 最大日市政原水", `${fmt(pk.max_hour_water, 1)} / ${fmt(pk.max_day_water, 0)}`, "m³/h · m³/d", `12h 应急蓄水池需求 ${fmt(pk.tank_12h_m3, 0)} m³`],
    ["年运行电费 + 水费 (OPEX)", fmt(pk.opex_wan, 1), "万元/年", `电价 ${APP_CFG.params.elec_price}元/kWh · 水价 ${APP_CFG.params.water_price}元/m³`],
    ["冷源主设备 + 水处理 CAPEX", fmt(pk.capex_total_wan, 1), "万元", `主设备 ${fmt(pk.capex_main_wan, 0)}万 + 水处理 ${fmt(pk.capex_wt_wan, 0)}万`],
    ["新风预处理与恒湿系统电耗", fmt(fa.fan_mwh + fa.humid_mwh, 1), "MWh/年", `设计新风 ${fmt(fa.design_m3h, 0)} m³/h · 加湿 ${fmt(fa.humid_t_yr, 0)} t/年`],
    ["★ 主选方案全年碳排放量", fmt(pk.carbon_t, 1), "tCO₂/年", `电网碳排因子 ${APP_CFG.params.carbon_factor} kgCO₂/kWh`],
  ];
  document.querySelector("#waterEcoTable tbody").innerHTML = ecoRows.map((r, i) => `
    <tr class="${i === 2 || i === 7 ? "total-row" : ""}">
      <td class="left">${r[0]}</td><td>${r[1]}</td><td class="center">${r[2]}</td><td class="left" style="color:var(--muted);">${r[3]}</td>
    </tr>
  `).join("");

  // ---- ECharts 1: PUE & WUE Side-by-Side (6 Schemes) ----
  const shortNames = ["方案1\n风液同源", "方案2\n离心冷机", "方案3\n风冷冷机", "方案4\n氟泵多联", "方案5\n一拖一SHU", "方案6\n间接蒸发冷"];
  const ch1 = getChart("chartPueWue");
  if (ch1) {
    ch1.setOption({
      tooltip: { trigger: "axis", axisPointer: { type: "shadow" } },
      legend: { top: 4, data: ["全年加权 PUE", "全年原水 WUE (L/kWh)"] },
      grid: { left: 48, right: 54, top: 42, bottom: 44 },
      xAxis: { type: "category", data: shortNames, axisLabel: { fontSize: 11, color: "#334155" } },
      yAxis: [
        { type: "value", name: "PUE", min: 1.0, max: Math.max(1.30, Math.ceil((Math.max(...schemes.map(x => x.kpis.pue)) + 0.04) * 20) / 20), splitLine: { lineStyle: { type: "dashed" } } },
        { type: "value", name: "WUE (L/kWh)", min: 0, splitLine: { show: false } }
      ],
      series: [
        {
          name: "全年加权 PUE", type: "bar", barMaxWidth: 26, yAxisIndex: 0,
          itemStyle: { color: "#1b365d", borderRadius: [5, 5, 0, 0] },
          label: { show: true, position: "top", formatter: p => p.value.toFixed(3), fontSize: 10, fontWeight: 700 },
          data: schemes.map(x => x.kpis.pue)
        },
        {
          name: "全年原水 WUE (L/kWh)", type: "bar", barMaxWidth: 26, yAxisIndex: 1,
          itemStyle: { color: "#0d9488", borderRadius: [5, 5, 0, 0] },
          label: { show: true, position: "top", formatter: p => p.value.toFixed(2), fontSize: 10, fontWeight: 700 },
          data: schemes.map(x => x.kpis.wue_raw)
        }
      ]
    });
  }

  // ---- ECharts 2: 1-12 Monthly Trend (6 Schemes) ----
  const ch2 = getChart("chartMonthly");
  if (ch2) {
    const isPue = MONTHLY_METRIC === "pue";
    const colors = ["#1b365d", "#0d9488", "#d97706", "#7c3aed", "#0284c7", "#ea580c"];
    ch2.setOption({
      tooltip: { trigger: "axis" },
      legend: { top: 2, right: 6, itemWidth: 14, textStyle: { fontSize: 10.5 } },
      grid: { left: 54, right: 18, top: 56, bottom: 28 },
      xAxis: { type: "category", data: Array.from({ length: 12 }, (_, i) => `${i + 1}月`) },
      yAxis: { type: "value", name: isPue ? "月度 PUE" : "月度 WUE", nameGap: 12, scale: isPue, splitLine: { lineStyle: { type: "dashed" } } },
      series: schemes.map((sc, idx) => ({
        name: sc.name.split("：")[1],
        type: "line",
        smooth: true,
        symbolSize: 5,
        lineStyle: { width: 2.3, color: colors[idx] },
        itemStyle: { color: colors[idx] },
        data: sc.monthly.map(m => isPue ? m.pue : m.wue)
      }))
    }, true);
  }

  // ---- ECharts 3: Primary Scheme Non-IT PUE Breakdown ----
  const ch3 = getChart("chartBreakdown");
  if (ch3) {
    const nonIt = psc.breakdown.slice(1);
    ch3.setOption({
      tooltip: { trigger: "axis", axisPointer: { type: "shadow" }, formatter: p => `${p[0].name}<br/>PUE 贡献: <b>+${p[0].value.toFixed(4)}</b>` },
      grid: { left: 160, right: 52, top: 10, bottom: 24 },
      xAxis: { type: "value", name: "+PUE", splitLine: { lineStyle: { type: "dashed" } } },
      yAxis: { type: "category", inverse: true, data: nonIt.map(b => b.label.replace(/^\d+\.\s*/, "")), axisLabel: { fontSize: 11 } },
      series: [{
        type: "bar", barMaxWidth: 18,
        itemStyle: { color: p => ["#2563eb", "#0d9488", "#0284c7", "#059669", "#14b8a6", "#64748b", "#d97706"][p.dataIndex % 7], borderRadius: [0, 4, 4, 0] },
        label: { show: true, position: "right", formatter: p => `+${p.value.toFixed(4)}`, fontSize: 10.5 },
        data: nonIt.map(b => b.pue_delta)
      }]
    });
  }

  // ---- ECharts 4: 4 Schemes TCO Composition ----
  const ch4 = getChart("chartTco");
  if (ch4) {
    ch4.setOption({
      tooltip: { trigger: "axis", axisPointer: { type: "shadow" } },
      legend: { top: 2 },
      grid: { left: 66, right: 20, top: 34, bottom: 28 },
      xAxis: { type: "category", data: shortNames.map(x => x.replace("\n", " ")) },
      yAxis: { type: "value", name: "万元", splitLine: { lineStyle: { type: "dashed" } } },
      series: [
        { name: "冷源+水处理CAPEX", type: "bar", stack: "tco", barMaxWidth: 36, itemStyle: { color: "#2563eb" }, data: schemes.map(x => x.kpis.capex_total_wan) },
        { name: `${tcoY}年累计电水费OPEX`, type: "bar", stack: "tco", barMaxWidth: 36, itemStyle: { color: "#0d9488", borderRadius: [4, 4, 0, 0] }, data: schemes.map(x => Number((x.kpis.opex_wan * tcoY).toFixed(1))) }
      ]
    });
  }
}

// ---------------- TAB 02: Rooms, Electrical Rooms & Global Params ----------------
function renderLoadsTab() {
  const rooms = APP_RES.loads.rooms;
  const s = APP_RES.loads.summary;
  const tbody = document.querySelector("#roomsTable tbody");

  tbody.innerHTML = rooms.map((r, i) => `
    <tr>
      <td><input class="cell-inp mini" value="${r.floor}" data-rtype="room" data-idx="${i}" data-field="floor" style="text-align:center;" /></td>
      <td class="left"><input class="cell-inp wide" value="${r.name}" data-rtype="room" data-idx="${i}" data-field="name" /></td>
      <td><input class="cell-inp" type="number" value="${r.area}" data-rtype="room" data-idx="${i}" data-field="area" /></td>
      <td><input class="cell-inp mini" type="number" step="0.1" value="${r.height}" data-rtype="room" data-idx="${i}" data-field="height" /></td>
      <td><input class="cell-inp mini" type="number" value="${r.a_kw}" data-rtype="room" data-idx="${i}" data-field="a_kw" /></td>
      <td><input class="cell-inp mini" type="number" value="${r.a_n}" data-rtype="room" data-idx="${i}" data-field="a_n" /></td>
      <td><input class="cell-inp mini" type="number" step="5" value="${Math.round(r.a_liq * 100)}" data-rtype="room" data-idx="${i}" data-field="a_liq_pct" /></td>
      <td><input class="cell-inp mini" type="number" value="${r.b_kw}" data-rtype="room" data-idx="${i}" data-field="b_kw" /></td>
      <td><input class="cell-inp mini" type="number" value="${r.b_n}" data-rtype="room" data-idx="${i}" data-field="b_n" /></td>
      <td><input class="cell-inp mini" type="number" step="5" value="${Math.round(r.b_liq * 100)}" data-rtype="room" data-idx="${i}" data-field="b_liq_pct" /></td>
      <td><strong>${fmt(r.it_tot, 0)}</strong></td>
      <td>${fmt(r.it_liq, 0)}</td>
      <td><strong>${fmt(r.q_wind_req, 1)}</strong></td>
      <td><input class="cell-inp mini blue" type="number" value="${r.ac_cap}" data-rtype="room" data-idx="${i}" data-field="ac_cap" /></td>
      <td><input class="cell-inp mini" type="number" value="${r.ac_m}" data-rtype="room" data-idx="${i}" data-field="ac_m" /></td>
      <td><input class="cell-inp mini blue" type="number" value="${r.ac_b}" data-rtype="room" data-idx="${i}" data-field="ac_b" /></td>
      <td><strong>${r.ac_ratio.toFixed(2)}</strong></td>
      <td class="center"><span class="badge ${r.ac_ok ? "badge-ok" : "badge-warn"}">${r.ac_status}</span></td>
      <td><input class="cell-inp mini blue" type="number" value="${r.cdu_cap}" data-rtype="room" data-idx="${i}" data-field="cdu_cap" /></td>
      <td><input class="cell-inp mini" type="number" value="${r.cdu_m}" data-rtype="room" data-idx="${i}" data-field="cdu_m" /></td>
      <td><input class="cell-inp mini blue" type="number" value="${r.cdu_b}" data-rtype="room" data-idx="${i}" data-field="cdu_b" /></td>
      <td><strong>${r.cdu_ratio.toFixed(2)}</strong></td>
      <td class="center"><span class="badge ${r.cdu_ok ? "badge-ok" : "badge-warn"}">${r.cdu_status}</span></td>
      <td class="center"><button class="btn btn-danger btn-sm" onclick="deleteRoom(${i})">删</button></td>
    </tr>
  `).join("") + `
    <tr class="total-row">
      <td class="center">合计</td>
      <td class="left">${s.active_rooms} 个机房 / ${s.total_racks} 机柜</td>
      <td>${fmt(s.total_area, 0)}</td><td>-</td>
      <td colspan="6" class="center">液冷整柜IT占比 <strong>${fmtPct(s.liq_ratio)}</strong> (散热占IT ${fmtPct(s.liq_heat_ratio ?? s.liq_ratio)})</td>
      <td>${fmt(s.it_total, 0)}</td>
      <td>${fmt(s.it_liq, 0)}</td>
      <td>${fmt(s.q_wind_design - s.q_elec_design, 1)}</td>
      <td>-</td><td>${s.wind_main_cnt - APP_RES.loads.elec_rooms.reduce((a, b) => a + b.ac_m, 0)}</td><td>-</td>
      <td>${s.ac_check_ratio.toFixed(2)}</td>
      <td class="center"><span class="badge ${s.warn_rooms_ac === 0 ? "badge-ok" : "badge-warn"}">${s.warn_rooms_ac === 0 ? "✓ 全部满足" : `⚠ ${s.warn_rooms_ac}间欠配`}</span></td>
      <td>-</td><td>${s.cdu_main_cnt}</td><td>${s.cdu_bak_cnt}</td>
      <td>${s.cdu_check_ratio.toFixed(2)}</td>
      <td class="center"><span class="badge ${s.warn_rooms_cdu === 0 ? "badge-ok" : "badge-warn"}">${s.warn_rooms_cdu === 0 ? "✓ 全部满足" : `⚠ ${s.warn_rooms_cdu}间欠配`}</span></td>
      <td>-</td>
    </tr>
  `;

  // Electrical rooms
  const erms = APP_RES.loads.elec_rooms;
  const eTbody = document.querySelector("#elecTable tbody");
  eTbody.innerHTML = erms.map((e, i) => `
    <tr>
      <td><input class="cell-inp mini" value="${e.floor}" data-rtype="elec" data-idx="${i}" data-field="floor" style="text-align:center;" /></td>
      <td class="left"><input class="cell-inp wide" value="${e.name}" data-rtype="elec" data-idx="${i}" data-field="name" /></td>
      <td><input class="cell-inp" type="number" value="${e.area}" data-rtype="elec" data-idx="${i}" data-field="area" /></td>
      <td><input class="cell-inp mini" type="number" value="${e.env}" data-rtype="elec" data-idx="${i}" data-field="env" /></td>
      <td><input class="cell-inp" type="number" value="${e.tx_kw}" data-rtype="elec" data-idx="${i}" data-field="tx_kw" /></td>
      <td><input class="cell-inp" type="number" value="${e.ups_kw}" data-rtype="elec" data-idx="${i}" data-field="ups_kw" /></td>
      <td><input class="cell-inp" type="number" step="0.1" value="${e.fix_kw}" data-rtype="elec" data-idx="${i}" data-field="fix_kw" /></td>
      <td><strong>${fmt(e.q_tot, 1)}</strong></td>
      <td><input class="cell-inp mini blue" type="number" value="${e.ac_cap}" data-rtype="elec" data-idx="${i}" data-field="ac_cap" /></td>
      <td><input class="cell-inp mini" type="number" value="${e.ac_m}" data-rtype="elec" data-idx="${i}" data-field="ac_m" /></td>
      <td><input class="cell-inp mini blue" type="number" value="${e.ac_b}" data-rtype="elec" data-idx="${i}" data-field="ac_b" /></td>
      <td>${fmt(e.ac_cap_tot, 1)}</td>
      <td><strong>${e.ac_ratio.toFixed(2)}</strong></td>
      <td class="center"><span class="badge ${e.ac_ok ? "badge-ok" : "badge-warn"}">${e.ac_status}</span></td>
      <td class="center"><button class="btn btn-danger btn-sm" onclick="deleteElec(${i})">删</button></td>
    </tr>
  `).join("") + `
    <tr class="total-row">
      <td class="center">合计</td><td class="left">配电及电池区汇总</td>
      <td colspan="5"></td>
      <td>${fmt(s.q_elec_design, 1)}</td><td>-</td>
      <td>${erms.reduce((a, b) => a + b.ac_m, 0)}</td>
      <td>${erms.reduce((a, b) => a + b.ac_b, 0)}</td>
      <td>${fmt(erms.reduce((a, b) => a + b.ac_cap_tot, 0), 1)}</td><td>-</td>
      <td class="center"><span class="badge ${s.warn_elec === 0 ? "badge-ok" : "badge-warn"}">${s.warn_elec === 0 ? "✓ 全部满足" : `⚠ ${s.warn_elec}处欠配`}</span></td>
      <td>-</td>
    </tr>
  `;

  // Global parameters form (includes V4 Standby Mode, Power Room AC Mode, and Fine PLF/OLF Mode)
  const p = APP_CFG.params;
  const gSelectHtml = `
    <div class="param-item">
      <label>★ 末端与冷源运行策略 (冷备 vs 热备)</label>
      <select data-gparam-str="standby_mode">
        <option value="冷备运行(N台满载)" ${(p.standby_mode || "冷备运行(N台满载)") === "冷备运行(N台满载)" ? "selected" : ""}>冷备运行 (N台满载)</option>
        <option value="热备运行(N+M全开均载)" ${p.standby_mode === "热备运行(N+M全开均载)" ? "selected" : ""}>热备运行 (N+M全开均载 · 当前折算${Math.round((s.hot_ratio || 0.8) * 100)}%)</option>
      </select>
    </div>
    <div class="param-item">
      <label>★ 配电间/电池间冷源耦合策略</label>
      <select data-gparam-str="elec_ac_mode">
        <option value="跟随主机房同源" ${(p.elec_ac_mode || "跟随主机房同源") === "跟随主机房同源" ? "selected" : ""}>跟随主机房同源</option>
        <option value="配电间独立氟泵多联" ${p.elec_ac_mode === "配电间独立氟泵多联" ? "selected" : ""}>配电间独立氟泵多联 (大型运营商机楼典型做法)</option>
      </select>
    </div>
    <div class="param-item">
      <label>★ PLF / OLF 核算模式 (有效PLF=${(s.plf_effective || p.plf_full).toFixed(4)})</label>
      <select data-gparam-str="plf_mode">
        <option value="快速系数模式" ${(p.plf_mode || "快速系数模式") === "快速系数模式" ? "selected" : ""}>快速系数模式 (PLF + OLF)</option>
        <option value="精细分项模式" ${p.plf_mode === "精细分项模式" ? "selected" : ""}>精细分项模式 (5项配电+2项动力)</option>
      </select>
    </div>
  `;
  const gFields = [
    ["elec_price", "当地工业综合电价 (元/kWh)", 0.01],
    ["water_price", "当地自来水价含排污 (元/m³)", 0.1],
    ["carbon_factor", "电网碳排放因子 (kgCO₂/kWh)", 0.001],
    ["tco_years", "TCO 全生命周期年限 (年)", 1],
    ["conc_n", "冷却塔循环水浓缩倍数 N", 0.5],
    ["tower_wt_yield", "超滤+软化水产水率 (0~1)", 0.01],
    ["ro_yield", "加湿/喷淋 RO 纯水产水率", 0.01],
    ["cond_recov", "凝结水回收利用率 (0~1)", 0.05],
    ["ach", "机房设计新风换气次数 (次/h)", 0.05],
    ["fresh_flow_ratio", "新风逐时运行风量系数 (0~1)", 0.05],
    ["plf_full", "满载配电损耗因子 PLF (快速模式)", 0.005],
    ["olf_full", "满载照明动力因子 OLF (快速模式)", 0.002],
    ["cdu_pwr_ratio", "液冷 CDU 泵比功率 (kW/kW)", 0.001],
    ["tes_minutes", "应急水蓄冷罐保障时间 (min)", 1],
    ["tank_hours", "应急原水/净水池保障 (h)", 1],
    ["fresh_preheat_tdb", "冬季新风防冻预热下限 (℃)", 1],
  ];
  const fineFields = p.plf_mode === "精细分项模式" ? [
    ["plf_it_ups", "精细PLF: IT UPS转换损耗", 0.001],
    ["plf_ac_ups", "精细PLF: 空调UPS转换损耗", 0.0005],
    ["plf_batt", "精细PLF: 电池充放电损耗", 0.0002],
    ["plf_tx", "精细PLF: 干式变压器损耗", 0.0005],
    ["plf_line", "精细PLF: 线路损耗", 0.001],
    ["olf_light", "精细OLF: 照明及其他", 0.0005],
    ["olf_power", "精细OLF: 监控/电梯动力", 0.0005],
  ] : [];
  document.getElementById("globalParamsGrid").innerHTML = gSelectHtml + [...gFields, ...fineFields].map(([k, lbl, st]) => `
    <div class="param-item">
      <label>${lbl}</label>
      <input type="number" step="${st}" value="${p[k] ?? 0}" data-gparam="${k}" />
    </div>
  `).join("");
}

window.deleteRoom = idx => {
  if (APP_CFG.rooms.length <= 1) return;
  APP_CFG.rooms.splice(idx, 1);
  scheduleRecalc(50);
};
window.deleteElec = idx => {
  APP_CFG.elec_rooms.splice(idx, 1);
  scheduleRecalc(50);
};

// ---------------- TAB 03~06: 4 Cold Sources ----------------
function renderColdSourceTab() {
  const sc = APP_RES.schemes[ACTIVE_CS_IDX];
  const k = sc.kpis;
  document.getElementById("csConfigTitle").textContent = `${sc.name} — 架构、温度工况与运行策略配置`;
  document.getElementById("csLiveKpi").textContent = `PUE ${k.pue.toFixed(4)} | WUE ${k.wue_raw.toFixed(4)} | 10年TCO ${fmt(k.tco_wan, 0)}万`;
  document.getElementById("csMainCapexBadge").textContent = `主设备合计：${fmt(sc.equip_main.total_pwr, 0)} kW · ${sc.equip_main.total_cnt} 台 · ${fmt(sc.equip_main.total_capex, 1)} 万元`;
  document.getElementById("csWtCapexBadge").textContent = `水处理合计：${fmt(sc.equip_wt.total_pwr, 1)} kW · ${sc.equip_wt.total_cnt} 台套 · ${fmt(sc.equip_wt.total_capex, 1)} 万元`;

  const form = document.getElementById("csConfigForm");
  const hxOpts = [1.0, 1.5, 2.0, 2.5];
  const hxSelHtml = (csKey, field, val) =>
    `<select data-cs="${csKey}" data-field="${field}">${hxOpts.map(v => `<option value="${v}" ${Math.abs(Number(val) - v) < 0.05 ? "selected" : ""}>${v.toFixed(1)} ℃${v === 1.5 ? " (推荐)" : (v === 1.0 ? " (高能效/大面积)" : "")}</option>`).join("")}</select>`;

  if (ACTIVE_CS_IDX === 0) {
    const c = APP_CFG.s1;
    form.innerHTML = `
      <div class="param-item"><label>★ 冷却塔系统架构</label>
        <select data-cs="s1" data-field="mode">
          <option ${c.mode === "闭式冷却塔直供" ? "selected" : ""}>闭式冷却塔直供</option>
          <option ${c.mode === "开式冷却塔+板式换热器" ? "selected" : ""}>开式冷却塔+板式换热器</option>
        </select>
      </div>
      <div class="param-item"><label>★ 水冷 DX 双冷源 COP 曲线模式</label>
        <select data-cs="s1" data-field="dx_curve_mode">
          <option ${(c.dx_curve_mode || "实测17点水进温曲线(17~33℃)") === "实测17点水进温曲线(17~33℃)" ? "selected" : ""}>实测17点水进温曲线(17~33℃)</option>
          <option ${c.dx_curve_mode === "自定义6档水进温曲线" ? "selected" : ""}>自定义6档水进温曲线</option>
        </select>
      </div>
      <div class="param-item"><label>★ 板式换热器端差 ΔT_hx (开式+板换生效)</label>${hxSelHtml("s1", "hx_dt", c.hx_dt ?? 1.5)}</div>
      <div class="param-item"><label>冷却水供回水温差 ΔT (℃)</label><input type="number" step="0.5" value="${c.dt}" data-cs="s1" data-field="dt" /></div>
      <div class="param-item"><label>闭式塔干冷切换干球 (℃)</label><input type="number" step="1" value="${c.dry_tdb}" data-cs="s1" data-field="dry_tdb" /></div>
      <div class="param-item"><label>主循环冷却水泵扬程 (m)</label><input type="number" step="1" value="${c.pump_head}" data-cs="s1" data-field="pump_head" /></div>
    `;
  } else if (ACTIVE_CS_IDX === 1) {
    const c = APP_CFG.s2;
    const temps = ["7/12℃", "12/18℃", "15/21℃", "18/24℃", "27/37℃"];
    const types = ["磁悬浮变频离心机", "常规变频离心机", "高温水变频离心机"];
    form.innerHTML = `
      <div class="param-item"><label>★ 冷水机组类型（联动12表实测COP）</label>
        <select data-cs="s2" data-field="chiller_type">${types.map(t => `<option ${c.chiller_type === t ? "selected" : ""}>${t}</option>`).join("")}</select>
      </div>
      <div class="param-item"><label>★ 冷冻水供回水温度工况（多温联动）</label>
        <select data-cs="s2" data-field="water_temp">${temps.map(t => `<option ${c.water_temp === t ? "selected" : ""}>${t}</option>`).join("")}</select>
      </div>
      <div class="param-item"><label>★ 自然冷板式换热器端差 ΔT_hx</label>${hxSelHtml("s2", "hx_dt", c.hx_dt ?? 1.5)}</div>
      <div class="param-item"><label>★ 冷机侧冷却塔型式</label>
        <select data-cs="s2" data-field="tower_type">
          <option ${c.tower_type === "开式冷却塔" ? "selected" : ""}>开式冷却塔</option>
          <option ${c.tower_type === "闭式冷却塔" ? "selected" : ""}>闭式冷却塔</option>
        </select>
      </div>
      <div class="param-item"><label>★ 液冷侧冷源耦合方式</label>
        <select data-cs="s2" data-field="liq_mode">
          <option ${c.liq_mode === "独立冷塔直供液冷" ? "selected" : ""}>独立冷塔直供液冷</option>
          <option ${c.liq_mode === "由冷机统一供冷" ? "selected" : ""}>由冷机统一供冷</option>
        </select>
      </div>
      <div class="param-item"><label>冷冻水泵扬程 (m)</label><input type="number" step="1" value="${c.chwp_head}" data-cs="s2" data-field="chwp_head" /></div>
    `;
  } else if (ACTIVE_CS_IDX === 2) {
    const c = APP_CFG.s3;
    const temps = ["7/12℃", "12/18℃", "15/21℃", "18/24℃", "27/37℃"];
    const types = ["风冷磁悬浮冷机", "风冷自然冷螺杆机"];
    const lts = ["闭式冷却塔", "开式冷却塔+板换", "闭式干冷器(无水)"];
    form.innerHTML = `
      <div class="param-item"><label>★ 风冷冷水机组类型</label>
        <select data-cs="s3" data-field="chiller_type">${types.map(t => `<option ${c.chiller_type === t ? "selected" : ""}>${t}</option>`).join("")}</select>
      </div>
      <div class="param-item"><label>★ 冷冻水供回水温度工况（多温联动）</label>
        <select data-cs="s3" data-field="water_temp">${temps.map(t => `<option ${c.water_temp === t ? "selected" : ""}>${t}</option>`).join("")}</select>
      </div>
      <div class="param-item"><label>★ 液冷侧冷塔 / 无水干冷器型式</label>
        <select data-cs="s3" data-field="liq_tower_type">${lts.map(t => `<option ${c.liq_tower_type === t ? "selected" : ""}>${t}</option>`).join("")}</select>
      </div>
      <div class="param-item"><label>★ 液冷隔离板换端差 ΔT_hx (开塔用)</label>${hxSelHtml("s3", "liq_hx_dt", c.liq_hx_dt ?? 1.5)}</div>
      <div class="param-item"><label>风冷全自然冷盘管风机 EER</label><input type="number" step="1" value="${c.fc_eer}" data-cs="s3" data-field="fc_eer" /></div>
      <div class="param-item"><label>冷冻水泵扬程 (m)</label><input type="number" step="1" value="${c.chwp_head}" data-cs="s3" data-field="chwp_head" /></div>
    `;
  } else if (ACTIVE_CS_IDX === 3) {
    const c = APP_CFG.s4;
    const lts = ["闭式冷却塔", "开式冷却塔+板换", "闭式干冷器(无水)"];
    const vs = ["典型磁悬浮多联(450kW)", "参考多联A", "参考多联B", "参考多联C", "参考多联D"];
    form.innerHTML = `
      <div class="param-item"><label>★ 多联氟泵参考机型 / 机型</label>
        <select data-cs="s4" data-field="vendor">${vs.map(v => `<option ${(c.vendor || "典型磁悬浮多联(450kW)") === v ? "selected" : ""}>${v}</option>`).join("")}</select>
      </div>
      <div class="param-item"><label>★ 夏季高温辅助微喷淋策略</label>
        <select data-cs="s4" data-field="spray_mode">
          <option ${c.spray_mode === "不配置喷淋" ? "selected" : ""}>不配置喷淋</option>
          <option ${c.spray_mode === "开启高温微喷淋" ? "selected" : ""}>开启高温微喷淋</option>
        </select>
      </div>
      <div class="param-item"><label>★ 液冷侧冷塔 / 无水干冷器型式</label>
        <select data-cs="s4" data-field="liq_tower_type">${lts.map(t => `<option ${c.liq_tower_type === t ? "selected" : ""}>${t}</option>`).join("")}</select>
      </div>
      <div class="param-item"><label>★ 液冷隔离板换端差 ΔT_hx (开塔用)</label>${hxSelHtml("s4", "liq_hx_dt", c.liq_hx_dt ?? 1.5)}</div>
      <div class="param-item"><label>多联室外主机单台冷量 (kW)</label><input type="number" step="50" value="${c.unit_cap}" data-cs="s4" data-field="unit_cap" /></div>
      <div class="param-item"><label>液冷侧供回水温差 ΔT (℃)</label><input type="number" step="0.5" value="${c.liq_dt}" data-cs="s4" data-field="liq_dt" /></div>
    `;
  } else if (ACTIVE_CS_IDX === 4) {
    const c = APP_CFG.s5 || (APP_CFG.s5 = { vendor: "参考机型D", unit_cap: 200, liq_tower_type: "闭式冷却塔", liq_hx_dt: 1.5, liq_dt: 8.0, liq_dry_tdb: 5.0, liq_pump_head: 35.0 });
    const lts = ["闭式冷却塔", "开式冷却塔+板换", "闭式干冷器(无水)"];
    const vs = ["参考机型A", "参考机型B", "参考机型C", "参考机型D"];
    form.innerHTML = `
      <div class="param-item"><label>★ 一拖一风冷氟泵(SHU) 参考机型</label>
        <select data-cs="s5" data-field="vendor">${vs.map(v => `<option ${c.vendor === v ? "selected" : ""}>${v}</option>`).join("")}</select>
      </div>
      <div class="param-item"><label>单台 SHU 额定显冷量 (kW)</label><input type="number" step="10" value="${c.unit_cap}" data-cs="s5" data-field="unit_cap" /></div>
      <div class="param-item"><label>★ 液冷侧冷塔 / 无水干冷器型式</label>
        <select data-cs="s5" data-field="liq_tower_type">${lts.map(t => `<option ${c.liq_tower_type === t ? "selected" : ""}>${t}</option>`).join("")}</select>
      </div>
      <div class="param-item"><label>★ 液冷隔离板换端差 ΔT_hx (开塔用)</label>${hxSelHtml("s5", "liq_hx_dt", c.liq_hx_dt ?? 1.5)}</div>
      <div class="param-item"><label>液冷侧供回水温差 ΔT (℃)</label><input type="number" step="0.5" value="${c.liq_dt}" data-cs="s5" data-field="liq_dt" /></div>
      <div class="param-item"><label>液冷循环泵扬程 (m)</label><input type="number" step="1" value="${c.liq_pump_head}" data-cs="s5" data-field="liq_pump_head" /></div>
    `;
  } else {
    const c = APP_CFG.s6 || (APP_CFG.s6 = { unit_cap: 250, liq_tower_type: "闭式冷却塔", liq_hx_dt: 1.5, liq_dt: 8.0, liq_dry_tdb: 5.0, liq_pump_head: 35.0 });
    const lts = ["闭式冷却塔", "开式冷却塔+板换", "闭式干冷器(无水)"];
    form.innerHTML = `
      <div class="param-item"><label>单台 IEC/AHU 额定冷量 (kW)</label><input type="number" step="10" value="${c.unit_cap}" data-cs="s6" data-field="unit_cap" /></div>
      <div class="param-item"><label>★ 液冷侧冷塔 / 无水干冷器型式</label>
        <select data-cs="s6" data-field="liq_tower_type">${lts.map(t => `<option ${c.liq_tower_type === t ? "selected" : ""}>${t}</option>`).join("")}</select>
      </div>
      <div class="param-item"><label>★ 液冷隔离板换端差 ΔT_hx (开塔用)</label>${hxSelHtml("s6", "liq_hx_dt", c.liq_hx_dt ?? 1.5)}</div>
      <div class="param-item"><label>液冷侧供回水温差 ΔT (℃)</label><input type="number" step="0.5" value="${c.liq_dt}" data-cs="s6" data-field="liq_dt" /></div>
      <div class="param-item"><label>12h / 24h 峰值原水需求 (自动核算)</label><input type="text" readonly value="${fmt(k.max_12h_water, 1)} / ${fmt(k.max_24h_water, 1)} m³" style="background:#f1f5f9;font-weight:700;" /></div>
      <div class="param-item"><label>三工况运行时长 (干 / 湿 / 湿+DX)</label><input type="text" readonly value="${k.mode_counts["干工况(零耗水)"] || 0}h / ${k.mode_counts["湿喷淋自然冷"] || 0}h / ${k.mode_counts["湿+DX补冷"] || 0}h" style="background:#f1f5f9;font-weight:700;" /></div>
    `;
  }

  // Vendor PK Card (shown for S4 & S5)
  const pkCard = document.getElementById("csVendorPkCard");
  if (pkCard) {
    if (sc.vendor_pk && sc.vendor_pk.length > 0) {
      pkCard.style.display = "block";
      const isS5 = (ACTIVE_CS_IDX === 4);
      document.getElementById("csVendorPkTitle").textContent = isS5
        ? "一拖一风冷氟泵 (SHU 200kW) 四组参考机型同工况比选（冷备 vs 热备对比）"
        : "风冷氟泵多联五组参考机型同工况实测 PK（典型多联450kW + 参考机型A / B / C / D）";
      const thead = document.querySelector("#csVendorPkTable thead");
      const tbody = document.querySelector("#csVendorPkTable tbody");
      if (isS5) {
        thead.innerHTML = `<tr><th class="left">参考机型</th><th>冷备年均COP</th><th>冷备全年PUE</th><th>热备年均COP</th><th>热备全年PUE</th><th>热备降PUE收益</th><th class="center">操作</th></tr>`;
        const minHot = Math.min(...sc.vendor_pk.map(x => x.pue_hot));
        tbody.innerHTML = sc.vendor_pk.map(v => `
          <tr style="${v.active ? "background:#f0fdfa;" : ""}">
            <td class="left"><strong>${v.vendor}</strong> ${v.pue_hot === minHot ? '<span class="badge badge-award">★热备最优</span>' : ""}</td>
            <td>${v.cop_cold.toFixed(2)}</td>
            <td>${v.pue_cold.toFixed(4)}</td>
            <td><strong>${v.cop_hot.toFixed(2)}</strong></td>
            <td class="hl-cell">${v.pue_hot.toFixed(4)}</td>
            <td style="color:${v.hot_delta < 0 ? "#059669" : "#d97706"};font-weight:700;">${v.hot_delta >= 0 ? "+" : ""}${v.hot_delta.toFixed(4)}</td>
            <td class="center">${v.active ? '<span class="badge badge-ok">✓ 当前选用</span>' : `<button class="btn btn-outline btn-sm" onclick="switchVendor('s5','${v.vendor}')">切换选用</button>`}</td>
          </tr>
        `).join("");
      } else {
        thead.innerHTML = `<tr><th class="left">参考多联机型</th><th>年均综合COP</th><th>全年加权PUE</th><th>制冷因子CLF</th><th class="center">操作</th></tr>`;
        const minP = Math.min(...sc.vendor_pk.map(x => x.pue));
        tbody.innerHTML = sc.vendor_pk.map(v => `
          <tr style="${v.active ? "background:#f0fdfa;" : ""}">
            <td class="left"><strong>${v.vendor}</strong> ${v.pue === minP ? '<span class="badge badge-award">★最低PUE</span>' : ""}</td>
            <td>${v.avg_cop.toFixed(2)}</td>
            <td class="hl-cell">${v.pue.toFixed(4)}</td>
            <td>${v.clf.toFixed(4)}</td>
            <td class="center">${v.active ? '<span class="badge badge-ok">✓ 当前选用</span>' : `<button class="btn btn-outline btn-sm" onclick="switchVendor('s4','${v.vendor}')">切换选用</button>`}</td>
          </tr>
        `).join("");
      }
    } else {
      pkCard.style.display = "none";
    }
  }

  // COP / EER Curve Chart
  const ch = getChart("chartCsCop");
  if (ch) {
    ch.setOption({
      tooltip: { trigger: "axis" },
      grid: { left: 46, right: 20, top: 26, bottom: 32 },
      xAxis: { type: "category", data: sc.cop_curve.map(x => x.label), axisLabel: { fontSize: 10.5 } },
      yAxis: { type: "value", name: "COP / EER", splitLine: { lineStyle: { type: "dashed" } } },
      series: [{
        type: "line", smooth: true, symbolSize: 8,
        lineStyle: { width: 3, color: "#0d9488" },
        itemStyle: { color: "#1b365d" },
        areaStyle: { color: "rgba(13, 148, 136, 0.14)" },
        label: { show: true, position: "top", fontWeight: 700, fontSize: 11 },
        data: sc.cop_curve.map(x => x.value)
      }]
    });
  }

  // Plate HX Specs Table for active Cold Source
  const hxTbody = document.querySelector("#csHxTable tbody");
  if (hxTbody && sc.hx_specs) {
    hxTbody.innerHTML = sc.hx_specs.map(h => `
      <tr>
        <td class="left"><strong>${h.role}</strong></td>
        <td class="center"><span class="badge ${h.active ? "badge-ok" : ""}">${h.active ? "✓ 启用" : "未启用"}</span></td>
        <td>${h.active ? fmt(h.q_kw, 1) : "-"}</td>
        <td class="center">${h.active ? `${h.main} + ${h.bak}` : "-"}</td>
        <td class="center hl-cell">${h.p_in.toFixed(1)}℃ → ${h.p_out.toFixed(1)}℃</td>
        <td class="center hl-cell">${h.s_in.toFixed(1)}℃ → ${h.s_out.toFixed(1)}℃</td>
        <td><strong>${h.approach.toFixed(1)} ℃</strong></td>
        <td>${h.lmtd.toFixed(2)}</td>
        <td>${h.active ? `${fmt(h.flow_p, 0)} / ${fmt(h.flow_s, 0)}` : "-"}</td>
        <td>${h.active ? `${fmt(h.area_unit, 0)} / <strong>${fmt(h.area_total, 0)}</strong>` : "-"}</td>
        <td>${h.dp_kpa.toFixed(0)}</td>
        <td class="left" style="color:var(--muted);">${h.material} · ${h.note}</td>
      </tr>
    `).join("");
  }

  // Main & Water Treatment BOM tables
  const renderBom = (tableId, bom, subtotalLabel) => {
    document.querySelector(`#${tableId} tbody`).innerHTML = bom.items.map(it => `
      <tr>
        <td class="center">${it.idx}</td>
        <td class="left"><strong>${it.name}</strong></td>
        <td>${fmt(it.req, 1)}</td>
        <td class="center">${it.unit}</td>
        <td>${it.spec === "-" ? "-" : fmt(it.spec, 0)}</td>
        <td>${fmt(it.pwr, 1)}</td>
        <td><strong>${it.main}</strong></td>
        <td>${it.bak}</td>
        <td><strong>${it.tot}</strong></td>
        <td>${fmt(it.cap, 1)}</td>
        <td class="center"><span class="badge ${it.status.startsWith("✓") ? "badge-ok" : (it.status.startsWith("⚠") ? "badge-warn" : "")}">${it.status}</span></td>
        <td>${fmt(it.price, 1)}</td>
        <td><strong>${fmt(it.capex, 1)}</strong></td>
        <td class="left" style="color:var(--muted);">${it.note}</td>
      </tr>
    `).join("") + `
      <tr class="total-row">
        <td></td><td class="left">${subtotalLabel}</td>
        <td colspan="3"></td><td>${fmt(bom.total_pwr, 1)}</td>
        <td colspan="2"></td><td>${bom.total_cnt}</td>
        <td colspan="3"></td><td>${fmt(bom.total_capex, 1)}</td><td class="left">主用总装机功率(kW) / 总投资估算(万元)</td>
      </tr>
    `;
  };
  renderBom("csMainEquipTable", sc.equip_main, "核心主设备小计");
  renderBom("csWtEquipTable", sc.equip_wt, "辅助水处理及水系统配套小计");
}

// ---------------- TAB 07: Chief HVAC Engineer Deep Review & Multi-Discipline Interfaces ----------------
function renderChiefTab() {
  const cr = APP_RES.chief_review;
  if (!cr) return;

  document.getElementById("chiefAdvisories").innerHTML = cr.advisories.map(txt =>
    `<div style="background:#f8fafc;border-left:4px solid var(--teal-600);padding:9px 13px;border-radius:6px;font-size:12.5px;line-height:1.55;">${txt}</div>`
  ).join("");

  document.querySelector("#chiefComplianceTable tbody").innerHTML = cr.compliance.map(c => `
    <tr>
      <td class="left"><strong>${c.scheme}</strong></td>
      <td class="hl-cell">${c.pue.toFixed(4)}</td>
      <td class="center"><span class="badge ${c.pue_ok ? "badge-ok" : "badge-warn"}">${c.pue_grade}</span></td>
      <td>${c.wue.toFixed(4)}</td>
      <td class="center"><span class="badge badge-blue">${c.wue_grade}</span></td>
    </tr>
  `).join("");

  document.querySelector("#chiefHxMasterTable tbody").innerHTML = cr.hx_master.map(h => `
    <tr style="${h.active ? "" : "opacity:0.55;"}">
      <td class="left"><strong>${h.scheme}</strong></td>
      <td class="left">${h.role}</td>
      <td class="center"><span class="badge ${h.active ? "badge-ok" : ""}">${h.active ? "启用" : "未启用"}</span></td>
      <td>${h.active ? fmt(h.q_kw, 1) : "-"}</td>
      <td class="center">${h.active ? `${h.main}+${h.bak}` : "-"}</td>
      <td class="center hl-cell">${h.p_in.toFixed(1)} → ${h.p_out.toFixed(1)}℃</td>
      <td class="center hl-cell">${h.s_in.toFixed(1)} → ${h.s_out.toFixed(1)}℃</td>
      <td><strong>${h.approach.toFixed(1)}℃</strong></td>
      <td>${h.lmtd.toFixed(2)}</td>
      <td>${h.active ? fmt(h.area_total, 0) : "-"}</td>
      <td>${h.dp_kpa.toFixed(0)}</td>
      <td class="left" style="color:var(--muted);">${h.material} · ${h.note}</td>
    </tr>
  `).join("");

  document.querySelector("#chiefHydTable tbody").innerHTML = cr.hydraulics.map(h => `
    <tr>
      <td class="left"><strong>${h.scheme}</strong></td>
      <td class="left">${h.loop}</td>
      <td>${fmt(h.flow, 1)}</td>
      <td class="center"><strong>${h.headers}×${h.dn}</strong></td>
      <td>${h.vel_ms.toFixed(2)}</td>
      <td>${h.r_pam.toFixed(1)}</td>
      <td>${fmt(h.vol_m3, 0)}</td>
      <td class="center"><span class="badge ${h.ok ? "badge-ok" : "badge-warn"}">${h.status}</span></td>
    </tr>
  `).join("");

  const fr = cr.freeze;
  document.getElementById("chiefFreezeBadge").textContent = `极低干球 ${fr.min_tdb}℃ · 推荐乙二醇 ${fr.glycol_pct}%`;
  document.getElementById("chiefGlycolBox").innerHTML =
    `<strong>冬季防冻设计结论：</strong> 当地年最低干球 <strong>${fr.min_tdb}℃</strong>（最高干/湿球 ${fr.max_tdb}/${fr.max_twb}℃，海拔 ${fr.altitude}m），推荐室外闭式环路乙二醇浓度 <strong style="color:var(--teal-600);">${fr.glycol_pct}%</strong>（冰点 ${fr.freeze_pt}℃，比热流量修正系数 ${fr.flow_corr.toFixed(2)}×）。<br/><span style="color:var(--muted);">${fr.note}</span>`;

  document.querySelector("#chiefCondTable tbody").innerHTML = fr.cond_checks.map(c => `
    <tr>
      <td class="left"><strong>${c.scheme}</strong></td>
      <td>${c.supply_t.toFixed(1)}</td>
      <td>${c.room_dp.toFixed(1)}</td>
      <td><strong>${c.margin >= 0 ? "+" : ""}${c.margin.toFixed(1)}</strong></td>
      <td class="center"><span class="badge ${c.ok ? "badge-ok" : "badge-warn"}">${c.status}</span></td>
      <td class="left" style="color:var(--muted);">${c.note}</td>
    </tr>
  `).join("");

  document.querySelector("#chiefStructTable tbody").innerHTML = cr.structural.map(s => `
    <tr>
      <td class="left"><strong>${s.scheme}</strong></td>
      <td><strong>${fmt(s.outdoor_area, 0)}</strong></td>
      <td>${fmt(s.outdoor_wet_t, 1)}</td>
      <td class="hl-cell">${s.roof_load_kn.toFixed(2)}</td>
      <td>${fmt(s.plant_area, 0)}</td>
      <td>${s.tes_wet_t > 0 ? fmt(s.tes_wet_t, 0) : "-"}</td>
      <td>${fmt(s.water_tank_area, 0)}</td>
      <td class="left" style="color:var(--muted);">${s.note}</td>
    </tr>
  `).join("");

  document.querySelector("#chiefElecTable tbody").innerHTML = cr.electrical.map(e => `
    <tr>
      <td class="left"><strong>${e.scheme}</strong></td>
      <td>${fmt(e.installed_kw, 0)}</td>
      <td class="hl-cell">${fmt(e.peak_run_kw, 0)}</td>
      <td><strong>${fmt(e.cont_ups_kw, 0)}</strong></td>
      <td class="hl-cell">${fmt(e.tx_kva, 0)}</td>
      <td class="left" style="color:var(--muted);">${e.note}</td>
    </tr>
  `).join("");
}

// ---------------- TAB 07~11: 8760 Hourly & Monthly (6 Schemes) ----------------
function renderHourlyTab() {
  const schemes = APP_RES.schemes;
  const ch = getChart("chartModes");
  if (ch) {
    const freeH = [
      schemes[0].kpis.mode_counts["DX全自然冷(≤18℃)"] ?? schemes[0].kpis.mode_counts["干冷运行"] ?? 0,
      schemes[1].kpis.mode_counts["完全自然冷"] || 0,
      schemes[2].kpis.mode_counts["完全自然冷"] || 0,
      schemes[3].kpis.mode_counts["低温氟泵自然冷"] || 0,
      schemes[4].kpis.mode_counts["低温氟泵自然冷"] || 0,
      schemes[5].kpis.mode_counts["干工况(零耗水)"] || 0,
    ];
    const hybH = [
      0,
      schemes[1].kpis.mode_counts["部分自然冷"] || 0,
      schemes[2].kpis.mode_counts["部分自然冷"] || 0,
      schemes[3].kpis.mode_counts["喷淋增效DX"] || 0,
      schemes[4].kpis.mode_counts["氟泵+DX混合"] || 0,
      schemes[5].kpis.mode_counts["湿喷淋自然冷"] || 0,
    ];
    const mechH = [
      schemes[0].kpis.mode_counts["DX混合/补冷"] ?? schemes[0].kpis.mode_counts["湿运行"] ?? 0,
      schemes[1].kpis.mode_counts["纯机械制冷"] || 0,
      schemes[2].kpis.mode_counts["纯机械制冷"] || 0,
      schemes[3].kpis.mode_counts["磁悬浮DX"] || 0,
      schemes[4].kpis.mode_counts["变频DX机械冷"] || 0,
      schemes[5].kpis.mode_counts["湿+DX补冷"] || 0,
    ];
    ch.setOption({
      tooltip: { trigger: "axis", axisPointer: { type: "shadow" } },
      legend: { top: 4 },
      grid: { left: 56, right: 16, top: 38, bottom: 38 },
      xAxis: { type: "category", data: ["方案1\n风液同源", "方案2\n离心冷机", "方案3\n风冷冷机", "方案4\n氟泵多联", "方案5\n一拖一SHU", "方案6\n间接蒸发冷"], axisLabel: { fontSize: 10.5 } },
      yAxis: { type: "value", max: 8760, name: "小时/年" },
      series: [
        { name: "干冷 / 全自然冷 / 氟泵", type: "bar", stack: "hr", barMaxWidth: 34, itemStyle: { color: "#059669" }, data: freeH },
        { name: "部分自然冷 / 湿喷淋 / 混合", type: "bar", stack: "hr", barMaxWidth: 34, itemStyle: { color: "#0284c7" }, data: hybH },
        { name: "机械制冷 / 湿+DX补冷", type: "bar", stack: "hr", barMaxWidth: 34, itemStyle: { color: "#1b365d" }, data: mechH },
      ]
    });
  }

  const fa = APP_RES.fresh_air;
  const faRows = [
    ["设计新风总风量", fmt(fa.design_m3h, 0), "m³/h", "按表一机房体积×换气次数自动取整汇总"],
    ["全年总新风量", fmt(fa.total_wan_m3, 1), "万m³/年", `含海拔密度修正 ρ = ${APP_RES.weather.air_density} kg/m³`],
    ["夏季新风预冷 / 冬季防冻预热", `${fa.precool_h} / ${fa.preheat_h}`, "h/年", "室外干球低于防冻下限自动电预热防冻"],
    ["恒湿机加湿 / 除湿运行时长", `${fa.humid_h} / ${fa.dehumid_h}`, "h/年", `主用恒湿机自动选型 ${fa.humid_main_cnt} 台`],
    ["最大小时加湿量 / 除湿量", `${fmt(fa.max_humid_kgh, 1)} / ${fmt(fa.max_dehumid_kgh, 1)}`, "kg/h", "决定 RO 纯水机组与恒湿机包络规模"],
    ["全年加湿总量 / 除湿总冷凝水", `${fmt(fa.humid_t_yr, 1)} / ${fmt(fa.condensate_m3_yr, 1)}`, "t/年 · m³", "冷凝水可按比例回收抵扣冷却塔补水"],
    ["新风系统 + 恒湿机年耗电", `${fmt(fa.fan_mwh, 1)} + ${fmt(fa.humid_mwh, 1)}`, "MWh/年", "六套冷源 8760h 引擎共享该负荷与电耗"],
  ];
  document.querySelector("#freshAirTable tbody").innerHTML = faRows.map(r => `
    <tr><td class="left"><strong>${r[0]}</strong></td><td>${r[1]}</td><td class="center">${r[2]}</td><td class="left" style="color:var(--muted);">${r[3]}</td></tr>
  `).join("");

  const mTbody = document.querySelector("#monthlyDetailTable tbody");
  mTbody.innerHTML = Array.from({ length: 12 }, (_, m) => {
    const ms = schemes.map(sc => sc.monthly[m]);
    const minP = Math.min(...ms.map(x => x.pue));
    const bestIdx = ms.findIndex(x => x.pue === minP);
    return `
      <tr>
        <td class="center"><strong>${m + 1}月</strong></td>
        <td>${ms[0].avg_tdb.toFixed(1)}</td><td>${ms[0].avg_twb.toFixed(1)}</td><td>${fmt(ms[0].it_mwh, 1)}</td>
        ${ms.map(x => `<td class="${x.pue === minP ? "hl-cell" : ""}">${x.pue.toFixed(4)}</td>`).join("")}
        <td class="center"><span class="badge badge-ok">${schemes[bestIdx].name.split("：")[1]}</span></td>
      </tr>
    `;
  }).join("") + `
    <tr class="total-row">
      <td class="center">全年加权</td>
      <td>${APP_RES.weather.avg_tdb.toFixed(1)}</td><td>${APP_RES.weather.avg_twb.toFixed(1)}</td>
      <td>${fmt(APP_RES.loads.summary.it_running * 8.76, 1)}</td>
      ${schemes.map(sc => `<td>${sc.kpis.pue.toFixed(4)}</td>`).join("")}
      <td class="center">${schemes.reduce((a, b) => a.kpis.pue < b.kpis.pue ? a : b).name.split("：")[1]}</td>
    </tr>
  `;
}

// ---------------- TAB 12: COP Reference DB (V4 Full Library) ----------------
function renderCopDbTab() {
  const db = APP_RES.cop_db;
  document.querySelector("#copWcTable tbody").innerHTML = db.water_cooled.map(r => `
    <tr>
      <td class="left"><strong>${r.type}</strong></td>
      <td class="center"><span class="badge badge-blue">${r.temp}</span></td>
      <td>${r.dt.toFixed(1)}℃</td>
      ${r.cops.map(v => `<td>${v.toFixed(2)}</td>`).join("")}
      <td>${r.pl_boost.toFixed(2)}×</td>
      <td class="left" style="color:var(--muted);">${r.source}</td>
    </tr>
  `).join("");

  document.querySelector("#copAcTable tbody").innerHTML = db.air_cooled.map(r => `
    <tr>
      <td class="left"><strong>${r.type}</strong></td>
      <td class="center"><span class="badge badge-blue">${r.temp}</span></td>
      <td>${r.fc_dt.toFixed(1)}℃</td>
      ${r.eers.map(v => `<td>${v.toFixed(2)}</td>`).join("")}
      <td class="left" style="color:var(--muted);">${r.source}</td>
    </tr>
  `).join("");

  document.querySelector("#copVrfTable tbody").innerHTML = db.vrf.map(r => `
    <tr>
      <td class="center"><strong>${r.tier}</strong></td>
      <td class="center">${r.range}</td>
      <td><strong>${r.c100.toFixed(2)}</strong></td>
      <td>${r.c75.toFixed(2)}</td>
      <td>${r.c50.toFixed(2)}</td>
      <td>${r.spray_boost.toFixed(2)}×</td>
      <td>${fmt(r.spray_kgh, 0)}</td>
      <td class="left">${r.mode}</td>
      <td class="left" style="color:var(--muted);">${r.source}</td>
    </tr>
  `).join("");

  // Table 4: DX Dual-Source 17-point real curve
  if (db.dx_dual && document.getElementById("copDxDualTable")) {
    const dx = db.dx_dual;
    document.querySelector("#copDxDualTable thead").innerHTML =
      `<tr><th class="left">进水温度(℃)</th>${dx.temps.map(t => `<th class="center">${t}℃</th>`).join("")}</tr>`;
    document.querySelector("#copDxDualTable tbody").innerHTML =
      `<tr><td class="left"><strong>实测整机COP</strong></td>${dx.cops.map(c => `<td class="center hl-cell">${c.toFixed(2)}</td>`).join("")}</tr>`;
  }

  // Table 5: SHU 4-Vendor 100% & 80% summary
  if (db.shu_vendors && document.getElementById("copShuTable")) {
    const sampleTs = [5, 10, 15, 20, 25, 30, 35, 40];
    const rows = [];
    Object.entries(db.shu_vendors).forEach(([vn, vd]) => {
      ["100", "80"].forEach(lp => {
        const arr = vd.cop_by_load[lp];
        if (!arr) return;
        const vals = sampleTs.map(t => {
          const idx = vd.temps.indexOf(t);
          return idx >= 0 ? arr[idx].toFixed(2) : "-";
        });
        rows.push(`<tr><td class="left"><strong>${vn}</strong></td><td class="center"><span class="badge ${lp === "80" ? "badge-ok" : "badge-blue"}">${lp === "100" ? "100%冷备" : "80%热备"}</span></td>${vals.map(v => `<td>${v}</td>`).join("")}<td class="left" style="color:var(--muted);">${vd.source}</td></tr>`);
      });
    });
    document.querySelector("#copShuTable tbody").innerHTML = rows.join("");
  }

  // Table 6: IEC/AHU 250kW
  if (db.iec_ahu && document.getElementById("copIecTable")) {
    const profs = db.iec_ahu.profiles;
    const iecRows = [
      ["100% 冷备运行 (250kW)", profs["100"], "11.5", "10.5", "4.0"],
      ["80% 热备均载 (200kW)", profs["80"], "13.9", "12.5", "5.3"],
    ];
    document.querySelector("#copIecTable tbody").innerHTML = iecRows.map(([lbl, pr, e1, e2, e3]) => `
      <tr>
        <td class="left"><strong>${lbl}</strong></td>
        <td>${pr.cap_kw}</td><td>${pr.in_fan_kw}</td><td>${pr.pump_kw}</td>
        <td>${pr.dry_tdb_max}℃</td><td class="hl-cell">${pr.dx_twb_min}℃</td>
        <td>${e1}</td><td>${e2}</td><td>${e3}</td>
        <td class="left" style="color:var(--muted);">${db.iec_ahu.source}</td>
      </tr>
    `).join("");
  }
}

window.switchVendor = function(csKey, vendorName) {
  if (!APP_CFG[csKey]) return;
  APP_CFG[csKey].vendor = vendorName;
  scheduleRecalc(20);
};

window.selectColdSource = function(idx) {
  ACTIVE_CS_IDX = Number(idx);
  document.querySelectorAll("#csSubtabs .subtab-btn").forEach((b, i) => {
    b.classList.toggle("active", i === ACTIVE_CS_IDX);
  });
  renderColdSourceTab();
  setTimeout(resizeVisibleCharts, 30);
};

window.jumpToTab = function(tabName) {
  const btn = document.querySelector(`.nav-item[data-tab="${tabName}"]`);
  if (btn) btn.click();
};

// ---------------- Event Wiring ----------------
document.addEventListener("DOMContentLoaded", () => {
  // Sidebar tab switching
  document.querySelectorAll(".nav-item").forEach(btn => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".nav-item").forEach(b => b.classList.remove("active"));
      document.querySelectorAll(".tab-panel").forEach(p => p.classList.remove("active"));
      btn.classList.add("active");
      ACTIVE_TAB = btn.dataset.tab;
      document.getElementById(`tab-${ACTIVE_TAB}`).classList.add("active");
      window.scrollTo({ top: 0, behavior: "instant" });
      setTimeout(resizeVisibleCharts, 40);
    });
  });

  // Cold Source sub-tabs handled cleanly via onclick="selectColdSource(idx)"

  // Topbar controls
  document.getElementById("projectName").addEventListener("input", e => {
    if (APP_CFG) APP_CFG.project_name = e.target.value;
  });
  document.getElementById("weatherSelect").addEventListener("change", e => {
    APP_CFG.weather_id = e.target.value;
    scheduleRecalc(20);
  });
  document.getElementById("itLoadRange").addEventListener("input", e => {
    const pct = Number(e.target.value);
    document.getElementById("itLoadLabel").textContent = `${pct}%`;
    APP_CFG.params.it_load_ratio = pct / 100.0;
    scheduleRecalc(120);
  });
  const sbSel = document.getElementById("standbyModeSel");
  if (sbSel) {
    sbSel.addEventListener("change", e => {
      APP_CFG.params.standby_mode = e.target.value;
      scheduleRecalc(20);
    });
  }

  // Weather Upload
  document.getElementById("weatherUpload").addEventListener("change", async e => {
    const file = e.target.files[0];
    if (!file) return;
    showToast("正在上传并校验 8760h 气象文件...");
    const fd = new FormData();
    fd.append("file", file);
    try {
      const resp = await fetch("/api/upload-weather", { method: "POST", body: fd });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.detail || "上传失败");
      WEATHER_LIST = data.weather_list;
      APP_CFG.weather_id = data.weather_id;
      populateTopbar();
      await runCalculate();
      showToast("✓ 自定义 8760h 气象已加载并完成全耦合重算！", false, 3000);
    } catch (err) {
      showToast("⚠ " + err.message, false, 4500);
    } finally {
      e.target.value = "";
    }
  });

  // Save / Load Project JSON (for Google Drive backup or reuse)
  document.getElementById("btnSaveJson").addEventListener("click", () => {
    const blob = new Blob([JSON.stringify(APP_CFG, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const proj = (APP_CFG.project_name || "数据中心暖通方案").replace(/[\\/:*?"<>|]/g, "_");
    a.href = url;
    a.download = `${proj}_配置快照V3.json`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 3000);
    showToast("✓ 项目配置 JSON 已保存（可直接上传 Google 云端备份）", false, 2800);
  });
  document.getElementById("loadJsonInput").addEventListener("change", async e => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      const txt = await file.text();
      APP_CFG = JSON.parse(txt);
      populateTopbar();
      await runCalculate();
      showToast("✓ 已成功载入项目配置并完成全耦合重算！", false, 2800);
    } catch (err) {
      showToast("⚠ JSON 配置文件格式错误", false, 3500);
    } finally {
      e.target.value = "";
    }
  });

  // Export buttons
  document.getElementById("btnExportQuick").addEventListener("click", () => exportExcel("quick"));
  document.getElementById("btnExportFull").addEventListener("click", () => exportExcel("full"));

  // Monthly PUE/WUE chart toggle
  document.getElementById("btnMonthPue").addEventListener("click", () => {
    MONTHLY_METRIC = "pue";
    document.getElementById("btnMonthPue").className = "btn btn-sm btn-primary";
    document.getElementById("btnMonthWue").className = "btn btn-sm btn-outline";
    renderDashboard();
  });
  document.getElementById("btnMonthWue").addEventListener("click", () => {
    MONTHLY_METRIC = "wue";
    document.getElementById("btnMonthWue").className = "btn btn-sm btn-primary";
    document.getElementById("btnMonthPue").className = "btn btn-sm btn-outline";
    renderDashboard();
  });

  // Primary scheme breakdown selector
  document.getElementById("primarySchemeSel").addEventListener("change", e => {
    PRIMARY_SCHEME_IDX = Number(e.target.value);
    renderDashboard();
  });

  // Delegated input handlers for Room / Elec / Global Params / Cold Source Params
  document.body.addEventListener("change", e => {
    const t = e.target;
    if (t.dataset.rtype === "room") {
      const rm = APP_CFG.rooms[Number(t.dataset.idx)];
      const f = t.dataset.field;
      if (f === "floor" || f === "name") rm[f] = t.value;
      else if (f === "a_liq_pct") rm.a_liq = Math.max(0, Math.min(1, Number(t.value) / 100));
      else if (f === "b_liq_pct") rm.b_liq = Math.max(0, Math.min(1, Number(t.value) / 100));
      else rm[f] = Number(t.value) || 0;
      scheduleRecalc(80);
    } else if (t.dataset.rtype === "elec") {
      const er = APP_CFG.elec_rooms[Number(t.dataset.idx)];
      const f = t.dataset.field;
      if (f === "floor" || f === "name") er[f] = t.value;
      else er[f] = Number(t.value) || 0;
      scheduleRecalc(80);
    } else if (t.dataset.gparam) {
      APP_CFG.params[t.dataset.gparam] = Number(t.value);
      scheduleRecalc(80);
    } else if (t.dataset.gparamStr) {
      APP_CFG.params[t.dataset.gparamStr] = t.value;
      if (t.dataset.gparamStr === "standby_mode") {
        const sb = document.getElementById("standbyModeSel");
        if (sb) sb.value = t.value;
      }
      scheduleRecalc(40);
    } else if (t.dataset.cs) {
      const c = APP_CFG[t.dataset.cs];
      const f = t.dataset.field;
      const numericSelectFields = ["hx_dt", "liq_hx_dt"];
      if (t.tagName === "SELECT" && !numericSelectFields.includes(f)) {
        c[f] = t.value;
      } else {
        c[f] = Number(t.value) || 0;
      }
      scheduleRecalc(60);
    }
  });

  // Auto-size all terminals button
  document.getElementById("btnAutoSizeTerm").addEventListener("click", () => {
    APP_RES.loads.rooms.forEach((rm, i) => {
      const cfgRm = APP_CFG.rooms[i];
      if (rm.q_wind_req > 0 && cfgRm.ac_cap > 0) {
        cfgRm.ac_m = Math.ceil(rm.q_wind_req / cfgRm.ac_cap);
        cfgRm.ac_b = Math.max(1, Math.ceil(cfgRm.ac_m / 4));
      } else { cfgRm.ac_m = 0; cfgRm.ac_b = 0; }
      if (rm.it_liq > 0 && cfgRm.cdu_cap > 0) {
        cfgRm.cdu_m = Math.ceil(rm.it_liq / cfgRm.cdu_cap);
        cfgRm.cdu_b = Math.max(1, Math.ceil(cfgRm.cdu_m / 4));
      } else { cfgRm.cdu_m = 0; cfgRm.cdu_b = 0; }
    });
    APP_RES.loads.elec_rooms.forEach((er, i) => {
      const cfgEr = APP_CFG.elec_rooms[i];
      if (er.q_tot > 0 && cfgEr.ac_cap > 0) {
        cfgEr.ac_m = Math.ceil(er.q_tot / cfgEr.ac_cap);
        cfgEr.ac_b = Math.max(1, Math.ceil(cfgEr.ac_m / 5));
      } else { cfgEr.ac_m = 0; cfgEr.ac_b = 0; }
    });
    runCalculate();
  });

  // Add room / elec / reset
  document.getElementById("btnAddRoom").addEventListener("click", () => {
    if (APP_CFG.rooms.length >= 20) { showToast("最多支持 20 间机房（对应 V3 表一容量）", false, 2500); return; }
    APP_CFG.rooms.push({
      floor: "6F", name: `新增智算机房${APP_CFG.rooms.length + 1}`, area: 800, height: 8.0, env: 30, light: 10, people: 2,
      a_kw: 40, a_n: 40, a_liq: 0.70, b_kw: 0, b_n: 0, b_liq: 0, c_kw: 0, c_n: 0, c_liq: 0,
      ac_type: "风墙/精密空调", ac_cap: 200, ac_pwr: 12.5, ac_m: 3, ac_b: 1, cdu_cap: 600, cdu_pwr: 12.5, cdu_m: 2, cdu_b: 1
    });
    runCalculate();
  });

  document.getElementById("btnAddElec").addEventListener("click", () => {
    if (APP_CFG.elec_rooms.length >= 7) { showToast("最多支持 7 个配电区（对应 V3 表二容量）", false, 2500); return; }
    APP_CFG.elec_rooms.push({
      floor: "6F", name: `新增配电区${APP_CFG.elec_rooms.length + 1}`, area: 1000, env: 28, tx_kw: 300, ups_kw: 120, fix_kw: 30,
      ac_type: "机房同源末端", ac_cap: 120, ac_pwr: 7.5, ac_m: 5, ac_b: 1
    });
    runCalculate();
  });

  document.getElementById("btnLoadLoudi48").addEventListener("click", () => fetchDefaults("loudi_48"));
  document.getElementById("btnLoadLoudi78").addEventListener("click", () => fetchDefaults("loudi_78"));
  document.getElementById("btnResetDefault").addEventListener("click", () => fetchDefaults("dongguan"));

  fetchDefaults("loudi_48");
});
