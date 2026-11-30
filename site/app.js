/* Inventory ABC dashboard - reads data/inventory.json (written by pipeline/process.py). */
"use strict";

const FONT = 'system-ui, -apple-system, "Segoe UI", sans-serif';
const CLASS_NAMES = { A: "A · high value", B: "B · medium value", C: "C · low value" };
const STATUS_TONE = { "Reorder now": "critical", Watch: "warning", Overstock: "serious", Healthy: "good" };

// Static icon markup (never built from data). Status is always icon + label, never colour alone.
const ICON = {
  critical: '<svg viewBox="0 0 20 20" aria-hidden="true"><circle cx="10" cy="10" r="9" fill="#d03b3b"/><path d="M10 5.3v5.6" stroke="#fff" stroke-width="2.2" stroke-linecap="round"/><circle cx="10" cy="14.4" r="1.3" fill="#fff"/></svg>',
  warning: '<svg viewBox="0 0 20 20" aria-hidden="true"><path d="M10 1.6 19.2 17.8H.8z" fill="#fab219" stroke="#fab219" stroke-width="1.2" stroke-linejoin="round"/><path d="M10 7.2v4.6" stroke="#0b0b0b" stroke-width="2" stroke-linecap="round"/><circle cx="10" cy="14.6" r="1.2" fill="#0b0b0b"/></svg>',
  serious: '<svg viewBox="0 0 20 20" aria-hidden="true"><rect x="1" y="1" width="18" height="18" rx="5" fill="#ec835a"/><path d="M5.8 12 10 7.8l4.2 4.2" stroke="#fff" stroke-width="2.2" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>',
  good: '<svg viewBox="0 0 20 20" aria-hidden="true"><circle cx="10" cy="10" r="9" fill="#0ca30c"/><path d="m5.9 10.3 2.8 2.8 5.4-5.6" stroke="#fff" stroke-width="2.2" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>',
  info: '<svg viewBox="0 0 20 20" aria-hidden="true"><circle cx="10" cy="10" r="9" fill="currentColor" opacity=".16"/><path d="M10 9v5" stroke="currentColor" stroke-width="2" stroke-linecap="round"/><circle cx="10" cy="6" r="1.2" fill="currentColor"/></svg>',
};

let DATA = null;
let SYM = "₹";
const state = { cats: new Set(), classes: new Set(), statuses: new Set(), q: "", sortKey: "rank", sortDir: 1 };
const charts = {};

/* ---------------- helpers ---------------- */
const $ = (id) => document.getElementById(id);
const css = (name) => getComputedStyle(document.documentElement).getPropertyValue(name).trim();
const classColor = (c) => css(`--class-${c.toLowerCase()}`);
const statusColor = (s) => css(`--st-${STATUS_TONE[s]}`);
const num = (v, d = 0) => (v == null ? "–" : Number(v).toLocaleString("en-IN", { maximumFractionDigits: d, minimumFractionDigits: d }));
const pct = (v, d = 0) => `${(v * 100).toFixed(d)}%`;

function money(v, digits) {
  if (v == null) return "–";
  const a = Math.abs(v);
  if (a >= 1e7) return `${SYM}${(v / 1e7).toFixed(digits ?? 2)} Cr`;
  if (a >= 1e5) return `${SYM}${(v / 1e5).toFixed(digits ?? 2)} L`;
  if (a >= 1e3) return `${SYM}${(v / 1e3).toFixed(digits ?? 1)}K`;
  return `${SYM}${Math.round(v).toLocaleString("en-IN")}`;
}
function moneyAxis(v) {
  if (v === 0) return "0";
  const a = Math.abs(v);
  const unit = a >= 1e7 ? 1e7 : a >= 1e5 ? 1e5 : a >= 1e3 ? 1e3 : 1;
  return money(v, Number.isInteger(Math.round((v / unit) * 1000) / 1000) ? 0 : 1);
}
const moneyFull = (v) => (v == null ? "–" : `${SYM}${Math.round(v).toLocaleString("en-IN")}`);

function el(tag, cls, text) {
  const n = document.createElement(tag);
  if (cls) n.className = cls;
  if (text != null) n.textContent = text;
  return n;
}
function swatch(color, round) {
  const s = el("span", `sw${round ? " round" : ""}`);
  s.style.background = color;
  return s;
}
function statusPill(status) {
  const tone = STATUS_TONE[status];
  const p = el("span", `pill ${tone}`);
  p.innerHTML = ICON[tone];
  p.append(document.createTextNode(status));
  return p;
}
function classBadge(c) {
  const b = el("span", "cls");
  b.append(swatch(classColor(c)), document.createTextNode(c));
  return b;
}

/* ---------------- tooltip for HTML marks ---------------- */
const tip = () => $("tip");
function showTip(lines, x, y) {
  const t = tip();
  t.replaceChildren();
  lines.forEach(([text, cls]) => t.append(el("div", cls, text)));
  t.classList.add("on");
  const r = t.getBoundingClientRect();
  const left = Math.min(window.innerWidth - r.width - 8, x + 14);
  const top = y + r.height + 20 > window.innerHeight ? y - r.height - 12 : y + 14;
  t.style.left = `${Math.max(8, left)}px`;
  t.style.top = `${Math.max(8, top)}px`;
}
const hideTip = () => tip().classList.remove("on");
function attachTip(node, lines) {
  node.tabIndex = 0;
  node.addEventListener("pointermove", (e) => showTip(lines, e.clientX, e.clientY));
  node.addEventListener("pointerleave", hideTip);
  node.addEventListener("focus", () => {
    const r = node.getBoundingClientRect();
    showTip(lines, r.left + r.width / 2, r.bottom);
  });
  node.addEventListener("blur", hideTip);
}

/* ---------------- filters ---------------- */
function filtered() {
  const q = state.q.trim().toLowerCase();
  return DATA.items.filter(
    (x) =>
      (!state.cats.size || state.cats.has(x.category)) &&
      (!state.classes.size || state.classes.has(x.abc_class)) &&
      (!state.statuses.size || state.statuses.has(x.status)) &&
      (!q || x.name.toLowerCase().includes(q) || x.sku.toLowerCase().includes(q)),
  );
}

function buildChips(container, values, set, render) {
  const host = $(container);
  host.replaceChildren();
  values.forEach(({ value, label, dot, icon }) => {
    const b = el("button", "chip");
    b.type = "button";
    b.setAttribute("aria-pressed", "false");
    if (dot) b.append(swatch(dot));
    if (dot) b.firstChild.className = "dot";
    if (icon) b.insertAdjacentHTML("beforeend", icon.replace("<svg ", '<svg width="14" height="14" '));
    b.append(document.createTextNode(label));
    b.addEventListener("click", () => {
      set.has(value) ? set.delete(value) : set.add(value);
      b.setAttribute("aria-pressed", String(set.has(value)));
      render();
    });
    host.append(b);
  });
}

function setupFilters() {
  const cats = [...new Set(DATA.items.map((x) => x.category))].sort();
  buildChips("f-cat", cats.map((c) => ({ value: c, label: c })), state.cats, renderAll);
  buildChips("f-cls", ["A", "B", "C"].map((c) => ({ value: c, label: c, dot: classColor(c) })), state.classes, renderAll);
  buildChips(
    "f-st",
    DATA.meta.status_order.map((s) => ({ value: s, label: s, icon: ICON[STATUS_TONE[s]] })),
    state.statuses,
    renderAll,
  );
  let t;
  $("f-q").addEventListener("input", (e) => {
    clearTimeout(t);
    t = setTimeout(() => { state.q = e.target.value; renderAll(); }, 120);
  });
  $("f-reset").addEventListener("click", () => {
    state.cats.clear(); state.classes.clear(); state.statuses.clear(); state.q = "";
    $("f-q").value = "";
    document.querySelectorAll(".chip").forEach((c) => c.setAttribute("aria-pressed", "false"));
    renderAll();
  });
}

/* ---------------- KPIs ---------------- */
function renderKpis(items) {
  const sum = (k, arr = items) => arr.reduce((a, x) => a + (x[k] || 0), 0);
  const reorder = items.filter((x) => x.status === "Reorder now");
  const watch = items.filter((x) => x.status === "Watch").length;
  const cover = items.filter((x) => x.days_of_cover != null).map((x) => x.days_of_cover);
  const inv = sum("inventory_value");
  const all = DATA.kpis.inventory_value;

  $("k-inv").textContent = money(inv);
  $("k-inv-sub").textContent = items.length === DATA.items.length ? `${moneyFull(inv)} in stock` : `${pct(inv / all, 0)} of ${money(all)} total`;
  $("k-skus").textContent = num(items.length);
  $("k-skus-sub").textContent = `${new Set(items.map((x) => x.category)).size} categories`;
  $("k-acv").textContent = money(sum("annual_consumption_value"));
  $("k-cash").textContent = money(sum("order_value", reorder));
  $("k-days").textContent = cover.length ? `${(cover.reduce((a, b) => a + b, 0) / cover.length).toFixed(0)} days` : "–";
  $("k-excess").textContent = money(sum("excess_value"));

  const kr = $("k-reorder");
  kr.replaceChildren();
  if (reorder.length) kr.insertAdjacentHTML("beforeend", ICON.critical);
  kr.append(document.createTextNode(num(reorder.length)));
  $("k-reorder-sub").textContent = `${watch} more on watch`;

  const abc = $("k-abc");
  abc.replaceChildren();
  ["A", "B", "C"].forEach((c) => {
    const s = el("span");
    s.append(swatch(classColor(c)), el("b", null, num(items.filter((x) => x.abc_class === c).length)));
    s.title = CLASS_NAMES[c];
    abc.append(s);
  });
}

/* ---------------- Chart 1: ABC segmented bars ---------------- */
function renderAbc(items) {
  const lg = $("lg-abc");
  lg.replaceChildren();
  ["A", "B", "C"].forEach((c) => {
    const s = el("span");
    s.append(swatch(classColor(c)), document.createTextNode(CLASS_NAMES[c]));
    lg.append(s);
  });

  const host = $("c-abc");
  host.replaceChildren();
  if (!items.length) { host.append(el("div", "empty", "No SKUs match the filters.")); return; }

  const rows = [
    { label: "Share of SKUs", value: (g) => g.length, fmt: (v) => `${num(v)} SKUs` },
    { label: "Share of annual consumption value", value: (g) => g.reduce((a, x) => a + x.annual_consumption_value, 0), fmt: money },
    { label: "Share of inventory value", value: (g) => g.reduce((a, x) => a + x.inventory_value, 0), fmt: money },
  ];
  rows.forEach((row) => {
    const groups = ["A", "B", "C"].map((c) => ({ c, v: row.value(items.filter((x) => x.abc_class === c)) }));
    const total = groups.reduce((a, g) => a + g.v, 0) || 1;
    const wrap = el("div", "segrow");
    const head = el("div", "seglabel");
    head.append(el("span", null, row.label));
    wrap.append(head);
    const bar = el("div", "segbar");
    bar.setAttribute("role", "img");
    bar.setAttribute("aria-label", `${row.label}: ` + groups.map((g) => `class ${g.c} ${pct(g.v / total)}`).join(", "));
    groups.forEach((g) => {
      if (g.v <= 0) return;
      const share = g.v / total;
      const seg = el("div", "seg");
      seg.style.background = classColor(g.c);
      seg.style.flex = `${share} 1 0`;
      seg.textContent = `${g.c} ${pct(share)}`;
      attachTip(seg, [[pct(share, 1), "v"], [`Class ${g.c} · ${row.fmt(g.v)}`, "k"]]);
      bar.append(seg);
    });
    wrap.append(bar);
    host.append(wrap);
  });
  // Drop any label that does not fit inside its block (value stays in tooltip + table).
  requestAnimationFrame(() => host.querySelectorAll(".seg").forEach((s) => { if (s.scrollWidth > s.clientWidth) s.textContent = ""; }));
}

/* ---------------- Chart.js charts ---------------- */
const valueLabels = {
  id: "valueLabels",
  afterDatasetsDraw(chart, _args, opts) {
    if (!opts || typeof opts.format !== "function") return;
    const { ctx } = chart;
    ctx.save();
    ctx.font = `600 12px ${FONT}`;
    ctx.fillStyle = css("--text-primary");
    chart.data.datasets.forEach((ds, di) => {
      const meta = chart.getDatasetMeta(di);
      if (meta.hidden) return;
      meta.data.forEach((bar, i) => {
        const v = ds.data[i];
        if (v == null) return;
        ctx.textAlign = "left";
        ctx.textBaseline = "middle";
        ctx.fillText(opts.format(v, i), bar.x + 6, bar.y);
      });
    });
    ctx.restore();
  },
};

function chartTheme() {
  Chart.defaults.font.family = FONT;
  Chart.defaults.font.size = 12;
  Chart.defaults.color = css("--text-secondary");
  Chart.defaults.borderColor = css("--grid");
}

function tooltipOpts(extra = {}) {
  return {
    backgroundColor: css("--surface"),
    titleColor: css("--text-primary"),
    bodyColor: css("--text-secondary"),
    borderColor: css("--axis"),
    borderWidth: 1,
    padding: 10,
    cornerRadius: 8,
    titleFont: { weight: "650", size: 13.5 },
    boxWidth: 12,
    boxHeight: 3,
    boxPadding: 5,
    usePointStyle: false,
    caretSize: 0,
    ...extra,
  };
}

function axis(title, extra = {}) {
  return {
    grid: { color: css("--grid"), drawTicks: false, lineWidth: 1 },
    border: { color: css("--axis") },
    ticks: { color: css("--text-muted"), padding: 6 },
    title: title ? { display: true, text: title, color: css("--text-secondary"), font: { size: 12 } } : { display: false },
    ...extra,
  };
}

function upsert(key, canvasId, config) {
  if (charts[key]) {
    charts[key].data = config.data;
    charts[key].options = config.options;
    charts[key].update();
  } else {
    charts[key] = new Chart($(canvasId), config);
  }
}

function renderInvByClass(items) {
  const classes = ["A", "B", "C"];
  const values = classes.map((c) => items.filter((x) => x.abc_class === c).reduce((a, x) => a + x.inventory_value, 0));
  const total = values.reduce((a, b) => a + b, 0) || 1;
  upsert("invcls", "c-invcls", {
    type: "bar",
    data: {
      labels: classes.map((c) => `Class ${c}`),
      datasets: [{
        data: values,
        backgroundColor: classes.map(classColor),
        hoverBackgroundColor: classes.map((c) => classColor(c) + "cc"),
        borderRadius: 4,
        borderSkipped: "start",
        maxBarThickness: 24,
      }],
    },
    options: {
      indexAxis: "y",
      maintainAspectRatio: false,
      animation: { duration: 250 },
      layout: { padding: { right: 110 } },
      scales: {
        x: axis(`Inventory value (${SYM})`, { beginAtZero: true, ticks: { color: css("--text-muted"), callback: moneyAxis, maxTicksLimit: 6 } }),
        y: axis(null, { grid: { display: false }, ticks: { color: css("--text-primary"), font: { weight: "600" } } }),
      },
      plugins: {
        legend: { display: false },
        valueLabels: { format: (v) => `${money(v)} · ${pct(v / total)}` },
        tooltip: tooltipOpts({
          callbacks: {
            title: (it) => moneyFull(it[0].raw),
            label: (it) => `${it.label} · ${pct(it.raw / total, 1)} of stock value`,
          },
        }),
      },
    },
  });
}

function renderTop10(items) {
  const top = [...items].sort((a, b) => b.annual_consumption_value - a.annual_consumption_value).slice(0, 10);
  const lg = $("lg-top");
  lg.replaceChildren();
  [...new Set(top.map((x) => x.abc_class))].sort().forEach((c) => {
    const s = el("span");
    s.append(swatch(classColor(c)), document.createTextNode(`Class ${c}`));
    lg.append(s);
  });
  upsert("top", "c-top", {
    type: "bar",
    data: {
      labels: top.map((x) => x.name),
      datasets: [{
        data: top.map((x) => x.annual_consumption_value),
        backgroundColor: top.map((x) => classColor(x.abc_class)),
        hoverBackgroundColor: top.map((x) => classColor(x.abc_class) + "cc"),
        borderRadius: 4,
        borderSkipped: "start",
        maxBarThickness: 18,
      }],
    },
    options: {
      indexAxis: "y",
      maintainAspectRatio: false,
      animation: { duration: 250 },
      layout: { padding: { right: 64 } },
      scales: {
        x: axis(null, { beginAtZero: true, ticks: { color: css("--text-muted"), callback: moneyAxis, maxTicksLimit: 5 } }),
        y: axis(null, {
          grid: { display: false },
          ticks: {
            color: css("--text-secondary"),
            autoSkip: false,
            callback(v) {
              const s = this.getLabelForValue(v);
              const max = window.innerWidth < 560 ? 18 : 30;
              return s.length > max ? `${s.slice(0, max - 1)}…` : s;
            },
          },
        }),
      },
      plugins: {
        legend: { display: false },
        valueLabels: { format: (v) => money(v) },
        tooltip: tooltipOpts({
          callbacks: {
            title: (it) => moneyFull(it[0].raw),
            label: (it) => {
              const x = top[it.dataIndex];
              return `${x.name} · ${x.sku}`;
            },
            afterLabel: (it) => {
              const x = top[it.dataIndex];
              return `Class ${x.abc_class} · ${num(x.annual_demand)} units/yr × ${moneyFull(x.unit_cost)}`;
            },
          },
        }),
      },
    },
  });
}

function renderScatter(items) {
  const lg = $("lg-scatter");
  lg.replaceChildren();
  const classes = ["A", "B", "C"].filter((c) => items.some((x) => x.abc_class === c));
  classes.forEach((c) => {
    const s = el("span");
    s.append(swatch(classColor(c), true), document.createTextNode(`Class ${c}`));
    lg.append(s);
  });
  const surface = css("--surface");
  upsert("scatter", "c-scatter", {
    type: "scatter",
    data: {
      datasets: classes.map((c) => {
        const pts = items.filter((x) => x.abc_class === c);
        return {
          label: `Class ${c}`,
          data: pts.map((x) => ({ x: x.annual_demand, y: x.inventory_value, item: x })),
          backgroundColor: classColor(c),
          borderColor: surface,
          borderWidth: 2,
          pointRadius: 5,
          pointHoverRadius: 7,
          pointHitRadius: 10,
          pointHoverBorderWidth: 2,
          pointHoverBorderColor: css("--text-primary"),
        };
      }),
    },
    options: {
      maintainAspectRatio: false,
      animation: { duration: 250 },
      interaction: { mode: "nearest", intersect: false, axis: "xy" },
      scales: {
        x: axis("Annual demand (units)", { beginAtZero: true, ticks: { color: css("--text-muted"), callback: (v) => num(v) } }),
        y: axis(`Inventory value (${SYM})`, { beginAtZero: true, ticks: { color: css("--text-muted"), callback: moneyAxis } }),
      },
      plugins: {
        legend: { display: false },
        tooltip: tooltipOpts({
          callbacks: {
            title: (it) => money(it[0].raw.y),
            label: (it) => `${it.raw.item.name}`,
            afterLabel: (it) => {
              const x = it.raw.item;
              return [`${x.sku} · Class ${x.abc_class} · ${x.status}`, `${num(x.annual_demand)} units/yr · ${num(x.days_of_cover, 0)} days of cover`];
            },
          },
        }),
      },
    },
  });
}

/* ---------------- Chart 4: reorder alert ---------------- */
function renderAlerts(items) {
  const host = $("c-alerts");
  host.replaceChildren();
  const rank = { "Reorder now": 0, Watch: 1 };
  const list = items
    .filter((x) => x.status in rank)
    .sort((a, b) => rank[a.status] - rank[b.status] || a.abc_class.localeCompare(b.abc_class) ||
      a.current_stock / a.reorder_point - b.current_stock / b.reorder_point);
  if (!list.length) { host.append(el("div", "empty", "No SKUs need reordering in this selection.")); return; }

  list.forEach((x) => {
    const row = el("div", "alert");
    const who = el("div", "who");
    const nm = el("div", "nm", x.name);
    nm.title = x.name;
    const sk = el("div", "sk");
    sk.append(statusPill(x.status), classBadge(x.abc_class), el("span", null, x.sku));
    who.append(nm, sk);

    const barCol = el("div", "bar");
    const scale = Math.max(x.reorder_point, x.current_stock) * 1.15 || 1;
    const bullet = el("div", "bullet");
    const fill = el("div", "fill");
    fill.style.width = `${(x.current_stock / scale) * 100}%`;
    fill.style.background = statusColor(x.status);
    const tick = el("div", "tick");
    tick.style.left = `calc(${(x.reorder_point / scale) * 100}% - 1px)`;
    bullet.append(fill, tick);
    attachTip(bullet, [
      [`${num(x.current_stock)} in stock`, "v"],
      [`Reorder point ${num(x.reorder_point)} · safety stock ${num(x.safety_stock)}`, "k"],
      [`${num(x.daily_demand, 1)} units/day · lead time ${num(x.lead_time_days)} days`, "k"],
    ]);
    const nums = el("div", "nums num");
    nums.append(el("span", null, `Stock ${num(x.current_stock)}`), el("span", null, `ROP ${num(x.reorder_point)}`));
    barCol.append(bullet, nums);

    const order = el("div", "order num");
    if (x.status === "Reorder now") {
      order.append(document.createTextNode("Order "), el("b", null, num(x.order_qty)), el("br"),
        el("span", "muted", money(x.order_value)));
    } else {
      order.append(el("span", "muted", "Order soon"), el("br"), el("span", "muted", `EOQ ${num(x.eoq)}`));
    }
    row.append(who, barCol, order);
    host.append(row);
  });
}

/* ---------------- Table ---------------- */
const COLUMNS = [
  { key: "name", label: "Product", render: (x) => { const d = el("div"); d.append(el("div", "pname", x.name), el("div", "psku", x.sku)); return d; } },
  { key: "category", label: "Category" },
  { key: "abc_class", label: "Class", render: (x) => classBadge(x.abc_class) },
  { key: "status", label: "Status", render: (x) => statusPill(x.status), sortVal: (x) => DATA.meta.status_order.indexOf(x.status) },
  { key: "current_stock", label: "Stock", r: true, fmt: (v) => num(v) },
  { key: "reorder_point", label: "Reorder point", r: true, fmt: (v) => num(v) },
  { key: "safety_stock", label: "Safety stock", r: true, fmt: (v) => num(v) },
  { key: "eoq", label: "EOQ", r: true, fmt: (v) => num(v) },
  { key: "days_of_cover", label: "Days of cover", r: true, fmt: (v) => num(v, 0) },
  { key: "unit_cost", label: "Unit cost", r: true, fmt: (v) => moneyFull(v) },
  { key: "inventory_value", label: "Inventory value", r: true, fmt: (v) => moneyFull(v) },
  { key: "annual_consumption_value", label: "Annual consumption value", r: true, fmt: (v) => moneyFull(v) },
  { key: "cumulative_pct", label: "Cumulative %", r: true, fmt: (v) => pct(v, 1) },
  { key: "order_qty", label: "Order qty", r: true, fmt: (v) => (v ? num(v) : "–") },
];

function renderTableHead() {
  const tr = el("tr");
  COLUMNS.forEach((c) => {
    const th = el("th", c.r ? "r" : "");
    const b = el("button");
    b.type = "button";
    const arrow = el("span", "arrow");
    if (state.sortKey === c.key) {
      arrow.textContent = state.sortDir > 0 ? "▲" : "▼";
      th.setAttribute("aria-sort", state.sortDir > 0 ? "ascending" : "descending");
    }
    b.append(document.createTextNode(c.label), arrow);
    b.addEventListener("click", () => {
      if (state.sortKey === c.key) state.sortDir *= -1;
      else { state.sortKey = c.key; state.sortDir = c.r ? -1 : 1; }
      renderTable(filtered());
    });
    th.append(b);
    tr.append(th);
  });
  $("tbl").tHead.replaceChildren(tr);
}

function renderTable(items) {
  renderTableHead();
  const col = COLUMNS.find((c) => c.key === state.sortKey);
  const val = col && col.sortVal ? col.sortVal : (x) => (state.sortKey === "rank" ? x.rank : x[state.sortKey]);
  const rows = [...items].sort((a, b) => {
    const va = val(a), vb = val(b);
    if (va == null) return 1;
    if (vb == null) return -1;
    return (typeof va === "string" ? va.localeCompare(vb) : va - vb) * state.sortDir;
  });
  const body = $("tbl").tBodies[0];
  body.replaceChildren();
  if (!rows.length) {
    const tr = el("tr"); const td = el("td", "empty", "No SKUs match the filters.");
    td.colSpan = COLUMNS.length; tr.append(td); body.append(tr); return;
  }
  const frag = document.createDocumentFragment();
  rows.forEach((x) => {
    const tr = el("tr");
    COLUMNS.forEach((c) => {
      const td = el("td", c.r ? "r" : "");
      if (c.render) td.append(c.render(x));
      else td.textContent = c.fmt ? c.fmt(x[c.key]) : x[c.key];
      tr.append(td);
    });
    frag.append(tr);
  });
  body.append(frag);
}

/* ---------------- Static sections ---------------- */
function renderStatic() {
  const m = DATA.meta;
  const dt = new Date(m.generated_at.replace(" UTC", "Z").replace(" ", "T"));
  const when = isNaN(dt) ? m.generated_at : dt.toLocaleString("en-IN", { dateStyle: "medium", timeStyle: "short" });
  $("meta").textContent = `Source: ${m.source_file} (Excel formulas) · Updated ${when} · ${DATA.items.length} SKUs`;

  const recs = $("recs");
  recs.replaceChildren();
  DATA.recommendations.forEach((r) => {
    const li = el("li");
    const ic = el("span");
    ic.innerHTML = ICON[r.severity] || ICON.info;
    ic.style.color = css("--accent");
    const body = el("div");
    body.append(el("div", "t", r.title), el("div", "d", r.detail));
    li.append(ic, body);
    recs.append(li);
  });

  const issues = $("issues");
  issues.replaceChildren();
  if (!DATA.issues.length) issues.append(el("li", null, "No problems found."));
  DATA.issues.forEach((i) => {
    const li = el("li");
    const ic = el("span");
    ic.innerHTML = i.level === "warning" ? ICON.warning : ICON.info;
    ic.style.color = css("--text-secondary");
    li.append(ic, el("div", null, i.message));
    issues.append(li);
  });

  const s = m.settings;
  const rows = [
    ["Source", `Formulas in ${m.source_file}${m.raw_file ? `; raw data imported from ${m.raw_file} on ${m.raw_imported_at}` : ""}`],
    ["Calculated by", m.calculated_by || "Excel formulas"],
    ["Annual consumption value", "Annual demand × unit cost"],
    ["ABC class", `Sort by consumption value; A ≤ ${pct(s.abc_thresholds.A)} cumulative, B ≤ ${pct(s.abc_thresholds.B)}, C = rest`],
    ["Daily demand", `Annual demand ÷ ${s.working_days_per_year} working days`],
    ["Holding cost / unit (H)", "Unit cost × holding cost %"],
    ["EOQ", "√(2 × annual demand × ordering cost ÷ H)"],
    ["Safety stock", "Daily demand × safety days"],
    ["Reorder point", "Daily demand × lead time + safety stock"],
    ["Days of cover", "Current stock ÷ daily demand"],
    ["Status", `Reorder now: stock ≤ ROP · Watch: ≤ ROP + ${pct(s.watch_buffer_pct)} · Overstock: > ${s.overstock_days} days of cover`],
  ];
  const dl = $("method");
  dl.replaceChildren();
  rows.forEach(([k, v]) => dl.append(el("dt", null, k), el("dd", null, v)));
}

/* ---------------- Render loop ---------------- */
function renderAll() {
  const items = filtered();
  $("showing").textContent = `Showing ${items.length} of ${DATA.items.length} SKUs`;
  renderKpis(items);
  renderAbc(items);
  renderAlerts(items);
  renderTable(items);
  if (window.Chart) {
    renderInvByClass(items);
    renderTop10(items);
    renderScatter(items);
  }
}

function rebuildCharts() {
  if (!window.Chart) return;
  Object.keys(charts).forEach((k) => { charts[k].destroy(); delete charts[k]; });
  chartTheme();
  renderAll();
}

function setupTheme() {
  const root = document.documentElement;
  const media = window.matchMedia("(prefers-color-scheme: dark)");
  const isDark = () => root.dataset.theme ? root.dataset.theme === "dark" : media.matches;
  $("theme").addEventListener("click", () => {
    root.dataset.theme = isDark() ? "light" : "dark";
    try { localStorage.setItem("inv-theme", root.dataset.theme); } catch (e) { /* storage unavailable */ }
    refreshColors();
  });
  media.addEventListener("change", () => { if (!root.dataset.theme) refreshColors(); });
}

function refreshColors() {
  document.querySelectorAll("#f-cls .chip .dot").forEach((d, i) => { d.style.background = classColor("ABC"[i]); });
  renderStatic();
  rebuildCharts();
}

function noChartLib() {
  ["c-invcls", "c-top", "c-scatter"].forEach((id) => {
    const box = $(id).parentElement;
    box.style.height = "auto";
    box.replaceChildren(el("div", "empty", "The chart library could not load. The same values are in the product table below."));
  });
}

async function init() {
  setupTheme();
  try {
    const res = await fetch("data/inventory.json", { cache: "no-cache" });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    DATA = await res.json();
  } catch (err) {
    const box = el("div", "error-box");
    box.append(
      el("strong", null, "Could not load data/inventory.json. "),
      document.createTextNode(
        location.protocol === "file:"
          ? "Open the dashboard through a web server: run  python -m http.server -d site  and visit http://localhost:8000."
          : "Run python pipeline/process.py to generate it, or check the GitHub Actions log.",
      ),
    );
    $("error").append(box);
    $("meta").textContent = "No data";
    return;
  }
  SYM = DATA.meta.currency_symbol || "₹";
  if (window.Chart) { Chart.register(valueLabels); chartTheme(); } else noChartLib();
  setupFilters();
  renderStatic();
  renderAll();
  let t;
  window.addEventListener("resize", () => { clearTimeout(t); t = setTimeout(() => renderAbc(filtered()), 150); });
}

init();
