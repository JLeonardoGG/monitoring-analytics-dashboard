const state = {
  filters: null,
  dashboard: null,
  currentTab: "resumen",
  preview: null,
};

const $ = (selector) => document.querySelector(selector);
const fmt = new Intl.NumberFormat("es-MX", { maximumFractionDigits: 0 });
const fmt1 = new Intl.NumberFormat("es-MX", { minimumFractionDigits: 1, maximumFractionDigits: 1 });
const fmt2 = new Intl.NumberFormat("es-MX", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

function formatNumber(value, decimals = 0) {
  if (decimals === 2) return fmt2.format(Number(value || 0));
  if (decimals === 1) return fmt1.format(Number(value || 0));
  return fmt.format(Number(value || 0));
}

function formatPercent(value) {
  return `${fmt1.format(Number(value || 0) * 100)}%`;
}

function formatSigned(value, decimals = 1) {
  const number = Number(value || 0);
  const prefix = number > 0 ? "+" : "";
  return `${prefix}${formatNumber(number, decimals)}`;
}

function optionList(select, values, selected, includeTodos = true) {
  const items = includeTodos ? ["Todos", ...values] : values;
  select.innerHTML = items.map((value) => `<option value="${escapeHtml(value)}">${escapeHtml(value)}</option>`).join("");
  select.value = items.includes(selected) ? selected : items[0] || "Todos";
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#039;" }[char]));
}

function currentFilters() {
  return {
    period: $("#period").value,
    periodFrom: $("#periodFrom").value,
    periodTo: $("#periodTo").value,
    turno: $("#turno").value,
    estado: $("#estado").value,
    cargo: $("#cargo").value,
    periodA: $("#periodA").value,
    periodB: $("#periodB").value,
  };
}

function toQuery(params) {
  return new URLSearchParams(params).toString();
}

async function fetchJson(url, options) {
  const response = await fetch(url, options);
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || "Error de comunicación");
  return data;
}

async function init() {
  await loadFilters();
  bindEvents();
  await refreshDashboard();
  $("#healthStatus").textContent = "Base local conectada";
}

async function loadFilters() {
  const filters = await fetchJson("/api/filters");
  state.filters = filters;
  $("#rowCount").textContent = `${formatNumber(filters.rowCount)} filas`;
  const periodKeys = filters.periods.map((period) => period.periodKey);
  optionList($("#period"), periodKeys, "Todos", true);
  optionList($("#periodFrom"), periodKeys, "Todos", true);
  optionList($("#periodTo"), periodKeys, "Todos", true);
  optionList($("#turno"), filters.turns, "Todos", true);
  optionList($("#estado"), filters.states, "Todos", true);
  optionList($("#cargo"), filters.cargos, filters.cargos.includes("ANALISTA") ? "ANALISTA" : "Todos", true);
  optionList($("#periodA"), periodKeys, periodKeys[0] || "Todos", false);
  optionList($("#periodB"), periodKeys, periodKeys[1] || periodKeys[0] || "Todos", false);
  renderPeriodInventory(filters.periodInventory);
  renderLoads(filters.loads);
  renderSettings(filters.settings);
  renderSettingsSummary(filters.settings);
}

function bindEvents() {
  for (const id of ["period", "periodFrom", "periodTo", "turno", "estado", "cargo", "periodA", "periodB"]) {
    $(`#${id}`).addEventListener("change", refreshDashboard);
  }
  $("#fileInput").addEventListener("change", previewUpload);
  $("#exportBtn").addEventListener("click", () => {
    window.location.href = `/api/export?${toQuery(currentFilters())}`;
  });
  $("#tabs").addEventListener("click", (event) => {
    const button = event.target.closest("button[data-tab]");
    if (!button) return;
    state.currentTab = button.dataset.tab;
    document.querySelectorAll(".tabs button").forEach((item) => item.classList.toggle("active", item === button));
      document.querySelectorAll(".tab-view").forEach((view) => view.classList.toggle("active", view.id === `tab-${state.currentTab}`));
  });
  $("#saveSettings").addEventListener("click", saveSettings);
  $("#analystSelect").addEventListener("change", () => {
    if (state.dashboard) renderAnalystDetail(state.dashboard);
  });
}

async function refreshDashboard() {
  const data = await fetchJson(`/api/dashboard?${toQuery(currentFilters())}`);
  state.dashboard = data;
  renderAll(data);
}

function renderAll(data) {
  renderKpis(data.kpis);
  renderInsights(data);
  renderBarTop(data.topAnalysts);
  renderDonut("#donutStatus", data.activeRetired);
  renderDonut("#donutStatus2", data.activeRetired);
  renderTrend("#trendChart", data.trend, "seguimientos", "incidencias");
  renderTrend("#desercionTrend", data.trend.map((item) => ({ ...item, desercionPct: item.desercion * 100 })), "desercionPct");
  renderTrend("#productivityTrend", data.trend, "productividadHora");
  renderHeatmap(data.heatmap, data.trend);
  renderComparisonBars(data.comparison);
  renderComparisonTable(data.comparison);
  renderAnalystDeltaTable(data.analystDeltas);
  renderRetiredImpact(data);
  renderScatter(data.scatter);
  renderAlerts(data.alerts);
  renderSettingsSummary(data.settings);
  renderAnalystDetail(data);
  renderAnalystTable(data.analysts || data.topAnalysts);
  renderQuality(data.quality);
}

function renderKpis(kpis) {
  const cards = [
    ["Históricos", kpis.historicos, "number", "var(--cyan)"],
    ["Activos", kpis.activos, "number", "var(--green)"],
    ["Deserción", kpis.desercion, "percent", "var(--pink)"],
    ["Productividad/hora", kpis.productividadHora, "decimal", "var(--amber)"],
    ["Seguimientos", kpis.seguimientos, "number", "var(--blue)"],
    ["Efectividad", kpis.efectividad, "percent", "var(--cyan)"],
    ["Calls/hora", kpis.callsHora, "decimal", "var(--amber)"],
    ["Pause horas", kpis.pauseHoras, "number", "var(--pink)"],
  ];
  $("#kpiGrid").innerHTML = cards.map(([title, value, kind, color]) => {
    const display = kind === "percent" ? formatPercent(value) : kind === "decimal" ? formatNumber(value, 1) : formatNumber(value);
    return `<article class="kpi-card"><div class="kpi-accent" style="background:${color}"></div><div class="kpi-body"><div class="kpi-title">${title}</div><div class="kpi-value">${display}</div></div></article>`;
  }).join("");
}

function renderInsights(data) {
  const top = data.insight.topAnalyst;
  $("#insights").innerHTML = [
    `Deserción: ${formatPercent(data.kpis.desercion)} (${formatNumber(data.kpis.retirados)} de ${formatNumber(data.kpis.historicos)} analistas históricos).`,
    `Productividad: ${formatNumber(data.kpis.productividadHora, 1)} seguimientos por hora conectada, con efectividad de ${formatPercent(data.kpis.efectividad)}.`,
    `Retirados concentran ${formatPercent(data.insight.retiredSeguimientosShare)} de seguimientos y ${formatPercent(data.insight.retiredIncidenciasShare)} de incidencias.`,
    top ? `Top: ${top.analista} lidera con ${formatNumber(top.seguimientos)} seguimientos.` : "No hay analistas en el filtro actual.",
  ].map((text) => `<p>${escapeHtml(text)}</p>`).join("");
}

function renderSettings(settings = {}) {
  if (!settings) return;
  $("#targetProductivity").value = Number(settings.min_productividad || 0).toFixed(1);
  $("#targetEffectiveness").value = (Number(settings.min_efectividad || 0) * 100).toFixed(1);
  $("#targetDesertion").value = (Number(settings.max_desercion || 0) * 100).toFixed(1);
  $("#targetPauseShare").value = (Number(settings.max_pause_share || 0) * 100).toFixed(1);
  $("#targetCallsHour").value = Number(settings.min_calls_hora || 0).toFixed(1);
}

function renderSettingsSummary(settings = {}) {
  const target = $("#settingsSummary");
  if (!target) return;
  const rows = [
    ["Productividad mínima", formatNumber(settings.min_productividad, 1)],
    ["Efectividad mínima", formatPercent(settings.min_efectividad)],
    ["Deserción máxima", formatPercent(settings.max_desercion)],
    ["Pausa máxima", formatPercent(settings.max_pause_share)],
    ["Calls/hora mínimo", formatNumber(settings.min_calls_hora, 1)],
  ];
  target.innerHTML = rows.map(([label, value]) => `<div class="mini-card"><span>${escapeHtml(label)}</span><strong>${escapeHtml(value)}</strong></div>`).join("");
}

function renderAlerts(alerts = []) {
  const target = $("#alertsList");
  if (!target) return;
  target.innerHTML = alerts.map((alert) => `
    <article class="alert-card ${escapeHtml(alert.level)}">
      <div class="alert-level">${escapeHtml(alert.level)}</div>
      <h3>${escapeHtml(alert.title)}</h3>
      <p>${escapeHtml(alert.message)}</p>
    </article>
  `).join("");
}

function emptyChart(selector, text = "Sin datos para este filtro.") {
  $(selector).innerHTML = `<div class="empty-state">${escapeHtml(text)}</div>`;
}

function renderBarTop(rows) {
  if (!rows.length) return emptyChart("#barTop");
  const width = 820;
  const height = 300;
  const left = 230;
  const max = Math.max(...rows.map((row) => row.seguimientos), 1);
  const barH = 18;
  const gap = 8;
  const contentW = width - left - 40;
  const svgRows = rows.map((row, i) => {
    const y = 24 + i * (barH + gap);
    const w = (row.seguimientos / max) * contentW;
    return `
      <text x="0" y="${y + 13}" class="bar-label">${escapeHtml(shortName(row.analista, 34))}</text>
      <rect x="${left}" y="${y}" width="${w}" height="${barH}" rx="3" fill="var(--blue)"></rect>
      <text x="${left + w + 8}" y="${y + 13}" class="axis-label">${formatNumber(row.seguimientos)}</text>`;
  }).join("");
  $("#barTop").innerHTML = `<svg class="svg-chart" viewBox="0 0 ${width} ${height}" role="img">${svgRows}</svg>`;
}

function renderDonut(selector, rows) {
  const total = rows.reduce((sum, row) => sum + row.value, 0);
  if (!total) return emptyChart(selector);
  const active = rows.find((row) => row.name === "Activo")?.value || 0;
  const retired = rows.find((row) => row.name === "Retirado")?.value || 0;
  const activePct = active / total;
  const retiredPct = retired / total;
  const activeDash = `${activePct * 100} ${100 - activePct * 100}`;
  const retiredDash = `${retiredPct * 100} ${100 - retiredPct * 100}`;
  $(selector).innerHTML = `
    <svg width="260" height="230" viewBox="0 0 260 230" role="img">
      <circle cx="130" cy="105" r="70" fill="none" stroke="#E5E7EB" stroke-width="28"></circle>
      <circle cx="130" cy="105" r="70" fill="none" stroke="var(--blue)" stroke-width="28" pathLength="100" stroke-dasharray="${activeDash}" transform="rotate(-90 130 105)"></circle>
      <circle cx="130" cy="105" r="70" fill="none" stroke="var(--pink)" stroke-width="28" pathLength="100" stroke-dasharray="${retiredDash}" stroke-dashoffset="${-activePct * 100}" transform="rotate(-90 130 105)"></circle>
      <text x="130" y="98" text-anchor="middle" font-size="26" font-weight="900" fill="#111827">${formatPercent(activePct)}</text>
      <text x="130" y="121" text-anchor="middle" font-size="12" font-weight="800" fill="#667085">activos</text>
    </svg>
    <div class="legend"><span style="--legend-color:var(--blue)">Activo ${formatNumber(active)}</span><span style="--legend-color:var(--pink)">Retirado ${formatNumber(retired)}</span></div>`;
}

function renderTrend(selector, rows, keyA, keyB) {
  if (!rows.length) return emptyChart(selector);
  const width = 820;
  const height = 300;
  const pad = { left: 58, right: 30, top: 24, bottom: 44 };
  const keys = keyB ? [keyA, keyB] : [keyA];
  const max = Math.max(...rows.flatMap((row) => keys.map((key) => Number(row[key] || 0))), 1);
  const pointsFor = (key) => rows.map((row, index) => {
    const x = pad.left + (rows.length === 1 ? 0 : index * ((width - pad.left - pad.right) / (rows.length - 1)));
    const y = height - pad.bottom - (Number(row[key] || 0) / max) * (height - pad.top - pad.bottom);
    return [x, y];
  });
  const line = (points) => points.map((point) => point.join(",")).join(" ");
  const labels = rows.map((row, index) => {
    const x = pad.left + (rows.length === 1 ? 0 : index * ((width - pad.left - pad.right) / (rows.length - 1)));
    return `<text x="${x}" y="${height - 16}" text-anchor="middle" class="axis-label">${escapeHtml(row.periodKey)}</text>`;
  }).join("");
  const grid = [0, 0.25, 0.5, 0.75, 1].map((ratio) => {
    const y = height - pad.bottom - ratio * (height - pad.top - pad.bottom);
    return `<line x1="${pad.left}" x2="${width - pad.right}" y1="${y}" y2="${y}" stroke="#E5E7EB"></line>`;
  }).join("");
  const first = pointsFor(keyA);
  const second = keyB ? pointsFor(keyB) : [];
  $(selector).innerHTML = `
    <svg class="svg-chart" viewBox="0 0 ${width} ${height}" role="img">
      ${grid}
      <polyline fill="none" stroke="var(--cyan)" stroke-width="4" points="${line(first)}"></polyline>
      ${first.map(([x, y]) => `<circle cx="${x}" cy="${y}" r="5" fill="var(--cyan)"></circle>`).join("")}
      ${keyB ? `<polyline fill="none" stroke="var(--pink)" stroke-width="4" points="${line(second)}"></polyline>${second.map(([x, y]) => `<circle cx="${x}" cy="${y}" r="5" fill="var(--pink)"></circle>`).join("")}` : ""}
      ${labels}
    </svg>`;
}

function renderHeatmap(rows, trend) {
  const periods = trend.map((item) => item.periodKey);
  if (!rows.length || !periods.length) {
    $("#heatmap").innerHTML = `<div class="empty-state">Sin datos.</div>`;
    return;
  }
  const max = Math.max(...rows.flatMap((row) => row.values.map((item) => item.value)), 1);
  $("#heatmap").style.setProperty("--period-count", periods.length);
  $("#heatmap").innerHTML = [
    `<div class="heat-row"><div></div>${periods.map((p) => `<div class="heat-label">${escapeHtml(p)}</div>`).join("")}</div>`,
    ...rows.map((row) => `<div class="heat-row"><div class="heat-label">${escapeHtml(row.turno)}</div>${row.values.map((item) => {
      const intensity = Math.max(0.18, item.value / max);
      return `<div class="heat-cell" style="background:rgba(49, 167, 184, ${intensity})">${formatNumber(item.value, 1)}</div>`;
    }).join("")}</div>`),
  ].join("");
}

function renderComparisonBars(rows) {
  if (!rows.length) return emptyChart("#comparisonBars");
  const width = 820;
  const height = 320;
  const left = 190;
  const max = Math.max(...rows.map((row) => Math.max(Math.abs(row.a), Math.abs(row.b))), 1);
  const svgRows = rows.slice(0, 8).map((row, i) => {
    const y = 26 + i * 34;
    const wa = Math.abs(row.a) / max * 250;
    const wb = Math.abs(row.b) / max * 250;
    return `
      <text x="0" y="${y + 17}" class="bar-label">${escapeHtml(row.label)}</text>
      <rect x="${left}" y="${y}" width="${wa}" height="12" rx="3" fill="var(--cyan)"></rect>
      <rect x="${left}" y="${y + 15}" width="${wb}" height="12" rx="3" fill="var(--pink)"></rect>
      <text x="${left + 270}" y="${y + 17}" class="axis-label">${row.kind === "percent" ? formatPercent(row.delta) : formatNumber(row.delta, 1)}</text>`;
  }).join("");
  $("#comparisonBars").innerHTML = `<svg class="svg-chart" viewBox="0 0 ${width} ${height}" role="img">${svgRows}</svg><div class="legend"><span style="--legend-color:var(--cyan)">Periodo A</span><span style="--legend-color:var(--pink)">Periodo B</span></div>`;
}

function renderComparisonTable(rows) {
  $("#comparisonTable").innerHTML = table(["Métrica", "Periodo A", "Periodo B", "Delta", "Delta %"], rows.map((row) => [
    row.label,
    row.kind === "percent" ? formatPercent(row.a) : formatNumber(row.a, 2),
    row.kind === "percent" ? formatPercent(row.b) : formatNumber(row.b, 2),
    row.kind === "percent" ? formatPercent(row.delta) : formatNumber(row.delta, 2),
    formatPercent(row.deltaPct),
  ]), [1, 2, 3, 4]);
}

function renderAnalystDeltaTable(deltas = { improvers: [], decliners: [] }) {
  const target = $("#analystDeltaTable");
  if (!target) return;
  const combined = [];
  for (const item of deltas.improvers || []) combined.push({ ...item, movement: "Mejora" });
  for (const item of deltas.decliners || []) {
    if (!combined.some((row) => row.analista === item.analista)) combined.push({ ...item, movement: "Baja" });
  }
  if (!combined.length) {
    target.innerHTML = `<div class="empty-state">Sin datos comparables.</div>`;
    return;
  }
  target.innerHTML = table(["Analista", "Movimiento", "Seg. A", "Seg. B", "Delta seg.", "Prod. A", "Prod. B", "Delta prod.", "Delta efec."], combined.map((row) => [
    row.analista,
    row.movement,
    formatNumber(row.seguimientosA),
    formatNumber(row.seguimientosB),
    formatSigned(row.deltaSeguimientos, 0),
    formatNumber(row.productividadA, 1),
    formatNumber(row.productividadB, 1),
    formatSigned(row.deltaProductividad, 1),
    `${formatSigned(row.deltaEfectividad * 100, 1)} pp`,
  ]), [2, 3, 4, 5, 6, 7, 8]);
}

function renderRetiredImpact(data) {
  $("#retiredImpact").innerHTML = [
    ["Seguimientos retirados", data.insight.retiredSeguimientosShare, "percent"],
    ["Incidencias retirados", data.insight.retiredIncidenciasShare, "percent"],
    ["Retirados históricos", data.kpis.retirados, "number"],
  ].map(([label, value, kind]) => `<div class="mini-card"><span>${label}</span><strong>${kind === "percent" ? formatPercent(value) : formatNumber(value)}</strong></div>`).join("");
}

function renderScatter(rows) {
  if (!rows.length) return emptyChart("#scatterChart");
  const width = 820;
  const height = 320;
  const pad = { left: 58, right: 30, top: 24, bottom: 44 };
  const maxX = Math.max(...rows.map((row) => row.efectividad), 1);
  const maxY = Math.max(...rows.map((row) => row.productividadHora), 1);
  const maxSize = Math.max(...rows.map((row) => row.seguimientos), 1);
  const points = rows.map((row) => {
    const x = pad.left + (row.efectividad / maxX) * (width - pad.left - pad.right);
    const y = height - pad.bottom - (row.productividadHora / maxY) * (height - pad.top - pad.bottom);
    const r = 4 + (row.seguimientos / maxSize) * 9;
    return `<circle cx="${x}" cy="${y}" r="${r}" fill="rgba(49,167,184,.72)"><title>${escapeHtml(row.analista)} · Efec. ${row.efectividad}% · Prod. ${row.productividadHora}</title></circle>`;
  }).join("");
  $("#scatterChart").innerHTML = `
    <svg class="svg-chart" viewBox="0 0 ${width} ${height}" role="img">
      <line x1="${pad.left}" x2="${width - pad.right}" y1="${height - pad.bottom}" y2="${height - pad.bottom}" stroke="#CBD5E1"></line>
      <line x1="${pad.left}" x2="${pad.left}" y1="${pad.top}" y2="${height - pad.bottom}" stroke="#CBD5E1"></line>
      ${points}
      <text x="${width / 2}" y="${height - 8}" text-anchor="middle" class="axis-label">Efectividad %</text>
      <text x="14" y="${height / 2}" text-anchor="middle" class="axis-label" transform="rotate(-90 14 ${height / 2})">Productividad/hora</text>
    </svg>`;
}

function renderAnalystTable(rows) {
  $("#analystTable").innerHTML = table(["Analista", "Estado", "Seguimientos", "Efectividad", "Prod/Hora", "Horas", "Pause"], rows.map((row) => [
    row.analista,
    row.estado,
    formatNumber(row.seguimientos),
    formatPercent(row.efectividad),
    formatNumber(row.productividadHora, 1),
    formatNumber(row.horas, 1),
    formatNumber(row.pauseHoras, 1),
  ]), [2, 3, 4, 5, 6]);
}

function renderAnalystDetail(data) {
  const details = data.analystDetails || [];
  const select = $("#analystSelect");
  if (!details.length) {
    select.innerHTML = "";
    $("#analystDetail").innerHTML = `<div class="empty-state">Sin analistas para este filtro.</div>`;
    emptyChart("#analystTrend");
    $("#analystPeriodTable").innerHTML = "";
    return;
  }
  const current = select.value;
  const selected = details.some((item) => item.analista === current) ? current : details[0].analista;
  select.innerHTML = details.map((item) => `<option value="${escapeHtml(item.analista)}">${escapeHtml(item.analista)}</option>`).join("");
  select.value = selected;
  const detail = details.find((item) => item.analista === select.value) || details[0];
  $("#analystDetail").innerHTML = [
    ["Estado", detail.estado, "text"],
    ["Seguimientos", detail.total.seguimientos, "number"],
    ["Incidencias", detail.total.incidencias, "number"],
    ["Efectividad", detail.total.efectividad, "percent"],
    ["Prod/Hora", detail.total.productividadHora, "decimal"],
    ["Pausa %", detail.total.pauseShare, "percent"],
  ].map(([label, value, kind]) => {
    const display = kind === "percent" ? formatPercent(value) : kind === "decimal" ? formatNumber(value, 1) : kind === "number" ? formatNumber(value) : value;
    return `<div class="mini-card"><span>${escapeHtml(label)}</span><strong>${escapeHtml(display)}</strong></div>`;
  }).join("");
  renderTrend("#analystTrend", detail.periods, "productividadHora");
  $("#analystPeriodTable").innerHTML = table(["Periodo", "Seguimientos", "Incidencias", "Efectividad", "Prod/Hora", "Horas", "Pause"], detail.periods.map((period) => [
    period.periodKey,
    formatNumber(period.seguimientos),
    formatNumber(period.incidencias),
    formatPercent(period.efectividad),
    formatNumber(period.productividadHora, 1),
    formatNumber(period.horas, 1),
    formatNumber(period.pauseHoras, 1),
  ]), [1, 2, 3, 4, 5, 6]);
}

function renderQuality(quality) {
  $("#qualityGrid").innerHTML = [
    ["Filas en base", quality.rows],
    ["Analistas vacíos", quality.missingAnalyst],
    ["Periodos vacíos", quality.missingPeriod],
    ["Horas en cero", quality.zeroHours],
    ["Seguimientos en cero", quality.zeroSeguimientos],
    ["Duplicados", quality.duplicates],
  ].map(([label, value]) => `<div class="mini-card"><span>${label}</span><strong>${formatNumber(value)}</strong></div>`).join("");
}

function renderPeriodInventory(periods = []) {
  if (!periods.length) {
    $("#periodTable").innerHTML = `<div class="empty-state">Aún no hay trimestres cargados.</div>`;
    return;
  }
  $("#periodTable").innerHTML = `
    <table>
      <thead>
        <tr>
          <th>Periodo</th>
          <th class="num">Filas</th>
          <th class="num">Analistas</th>
          <th class="num">Seguimientos</th>
          <th></th>
        </tr>
      </thead>
      <tbody>
        ${periods.map((period) => `
          <tr>
            <td><strong>${escapeHtml(period.periodKey)}</strong><br><small>${escapeHtml(period.label)}</small></td>
            <td class="num">${formatNumber(period.rowCount)}</td>
            <td class="num">${formatNumber(period.analystCount)}</td>
            <td class="num">${formatNumber(period.seguimientos)}</td>
            <td class="num"><button class="danger-button delete-period" data-period="${escapeHtml(period.periodKey)}">Eliminar</button></td>
          </tr>
        `).join("")}
      </tbody>
    </table>`;
  document.querySelectorAll(".delete-period").forEach((button) => {
    button.addEventListener("click", () => deletePeriod(button.dataset.period));
  });
}

function renderLoads(loads = []) {
  $("#loadsTable").innerHTML = loads.length ? table(["Archivo", "Fecha", "Filas"], loads.map((load) => [load.filename, load.importedAt, formatNumber(load.rowCount)]), [2]) : `<div class="empty-state">Sin cargas registradas.</div>`;
}

function table(headers, rows, numericIndexes = []) {
  return `<table><thead><tr>${headers.map((header, i) => `<th class="${numericIndexes.includes(i) ? "num" : ""}">${escapeHtml(header)}</th>`).join("")}</tr></thead><tbody>${rows.map((row) => `<tr>${row.map((cell, i) => `<td class="${numericIndexes.includes(i) ? "num" : ""}">${escapeHtml(cell)}</td>`).join("")}</tr>`).join("")}</tbody></table>`;
}

function shortName(name, length) {
  return name.length > length ? `${name.slice(0, length - 1)}…` : name;
}

async function previewUpload(event) {
  const file = event.target.files[0];
  if (!file) return;
  const box = $("#previewBox");
  box.classList.remove("is-empty");
  box.innerHTML = "Leyendo archivo...";
  const form = new FormData();
  form.append("file", file);
  try {
    const preview = await fetchJson("/api/import/preview", { method: "POST", body: form });
    state.preview = preview;
    renderPreview(preview);
  } catch (error) {
    box.innerHTML = `<strong>No se pudo leer el archivo.</strong><br>${escapeHtml(error.message)}`;
  }
}

function renderPreview(preview) {
  const hasConflicts = preview.periodSources.some((period) => period.existingRows > 0);
  const periods = preview.periodSources.map((period, index) => `
    <div class="preview-period">
      <strong>${escapeHtml(period.sourceName)} · ${escapeHtml(period.periodKey)}</strong>
      <span>${formatNumber(period.rowCount)} filas${period.existingRows ? ` · ya existen ${formatNumber(period.existingRows)} filas en base` : ""}</span>
      <div class="split" style="margin-top:8px">
        <label>Año<input data-source="${escapeHtml(period.sourceName)}" data-field="year" value="${period.year}" /></label>
        <label>Trim.<select data-source="${escapeHtml(period.sourceName)}" data-field="quarter">
          ${[1, 2, 3, 4].map((q) => `<option value="${q}" ${q === period.quarter ? "selected" : ""}>T${q}</option>`).join("")}
        </select></label>
      </div>
    </div>`).join("");
  $("#previewBox").innerHTML = `
    <strong>${escapeHtml(preview.filename)}</strong><br>
    ${formatNumber(preview.rowCount)} filas detectadas
    ${preview.errors.length ? `<p>${preview.errors.length} advertencias de lectura.</p>` : ""}
    ${periods}
    ${hasConflicts ? `<div class="conflict-note">No se puede guardar: uno o más trimestres ya existen. Elimínalos primero en Calidad > Periodos cargados.</div>` : ""}
    <div class="preview-actions">
      <button class="primary-button" id="commitUpload" ${hasConflicts ? "disabled" : ""}>Guardar en base</button>
      <button class="ghost-button" id="clearPreview">Cancelar</button>
    </div>`;
  $("#commitUpload").addEventListener("click", commitUpload);
  $("#clearPreview").addEventListener("click", () => {
    state.preview = null;
    $("#previewBox").classList.add("is-empty");
    $("#previewBox").innerHTML = "Sin archivo en vista previa.";
    $("#fileInput").value = "";
  });
}

async function commitUpload() {
  if (!state.preview) return;
  const mappings = {};
  $("#previewBox").querySelectorAll("[data-source]").forEach((input) => {
    const source = input.dataset.source;
    mappings[source] = mappings[source] || {};
    mappings[source][input.dataset.field] = input.value;
  });
  $("#commitUpload").textContent = "Guardando...";
  try {
    const result = await fetchJson("/api/import/commit", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ uploadId: state.preview.uploadId, mappings, replaceExisting: false }),
    });
    state.preview = null;
    $("#previewBox").innerHTML = `<strong>Carga guardada.</strong><br>${formatNumber(result.inserted)} filas integradas.`;
    $("#fileInput").value = "";
    await loadFilters();
    await refreshDashboard();
  } catch (error) {
    $("#commitUpload").textContent = "Guardar en base";
    $("#previewBox").insertAdjacentHTML("beforeend", `<div class="conflict-note">${escapeHtml(error.message)}</div>`);
  }
}

async function deletePeriod(periodKey) {
  const ok = confirm(`Esto eliminará todos los datos de ${periodKey}. Después podrás cargar ese trimestre de nuevo. ¿Continuar?`);
  if (!ok) return;
  await fetchJson("/api/period/delete", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ periodKey }),
  });
  await loadFilters();
  await refreshDashboard();
}

async function saveSettings() {
  const button = $("#saveSettings");
  button.textContent = "Guardando...";
  button.disabled = true;
  const payload = {
    min_productividad: Number($("#targetProductivity").value || 0),
    min_efectividad: Number($("#targetEffectiveness").value || 0) / 100,
    max_desercion: Number($("#targetDesertion").value || 0) / 100,
    max_pause_share: Number($("#targetPauseShare").value || 0) / 100,
    min_calls_hora: Number($("#targetCallsHour").value || 0),
  };
  try {
    const result = await fetchJson("/api/settings", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    state.filters = result.filters;
    renderSettings(result.settings);
    await refreshDashboard();
  } finally {
    button.textContent = "Guardar metas";
    button.disabled = false;
  }
}

init().catch((error) => {
  $("#healthStatus").textContent = "Error";
  document.body.insertAdjacentHTML("beforeend", `<pre style="position:fixed;bottom:0;left:0;right:0;background:#7f1d1d;color:white;padding:16px">${escapeHtml(error.stack || error.message)}</pre>`);
});
