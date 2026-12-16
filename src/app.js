"use strict";
// Interface da app. O núcleo (leitura do Excel, cálculos) está em core.js e xlsx.js.

let NEW_ITEMS = [], NEW_INIT_FOR = null, APP_INFO = { version: "", packaged: false };
const bridge = window.api || null;   // ponte para o processo principal (preload.js)
const OPEN_ORDERS = new Set();
let CURRENT = "home", ordQuery = "";

// =====================================================================
// ícones (traço simples, herdam a cor do texto)
// =====================================================================
const I = p => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">${p}</svg>`;
const ICON = {
  home: I('<path d="M3 11.5 12 4l9 7.5"/><path d="M5.5 10v9.5h13V10"/><path d="M10 19.5v-5h4v5"/>'),
  orders: I('<rect x="4" y="3.5" width="16" height="17" rx="2.5"/><path d="M8 8.5h8M8 12.5h8M8 16.5h5"/>'),
  new: I('<circle cx="12" cy="12" r="8.5"/><path d="M12 8v8M8 12h8"/>'),
  stock: I('<circle cx="12" cy="12" r="8.5"/><circle cx="12" cy="12" r="3"/><path d="M12 3.5v5.5"/>'),
  money: I('<rect x="3" y="6" width="18" height="12" rx="2.5"/><circle cx="12" cy="12" r="2.6"/><path d="M6.5 9.5v5M17.5 9.5v5"/>'),
  calc: I('<rect x="5" y="3" width="14" height="18" rx="2.5"/><path d="M8.5 7h7"/><path d="M8.5 11.5h.01M12 11.5h.01M15.5 11.5h.01M8.5 15h.01M12 15h.01M15.5 15h.01M8.5 18h.01M12 18h.01M15.5 18h.01"/>'),
  data: I('<ellipse cx="12" cy="6" rx="7.5" ry="2.8"/><path d="M4.5 6v12c0 1.5 3.4 2.8 7.5 2.8s7.5-1.3 7.5-2.8V6"/><path d="M4.5 12c0 1.5 3.4 2.8 7.5 2.8s7.5-1.3 7.5-2.8"/>'),
  settings: I('<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/>'),
  clock: I('<circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/>'),
  box: I('<path d="M3.5 7.5 12 3l8.5 4.5v9L12 21l-8.5-4.5z"/><path d="M3.5 7.5 12 12l8.5-4.5M12 12v9"/>'),
  trend: I('<path d="M3.5 17 9 11.5l4 4L20.5 8"/><path d="M15 8h5.5v5.5"/>'),
  alert: I('<path d="M12 4 2.8 19.5h18.4z"/><path d="M12 10v4.5M12 17.2h.01"/>'),
  info: I('<circle cx="12" cy="12" r="8.5"/><path d="M12 11v5M12 8h.01"/>'),
  check: I('<circle cx="12" cy="12" r="8.5"/><path d="m8.3 12.3 2.5 2.5 4.9-5.1"/>'),
  chev: I('<path d="m9 6 6 6-6 6"/>'),
  euro: I('<path d="M17.5 6.5A7 7 0 1 0 17.5 17.5"/><path d="M4.5 10h9M4.5 14h9"/>'),
  print: I('<path d="M7 8V3.5h10V8"/><rect x="3.5" y="8" width="17" height="8.5" rx="2"/><path d="M7 14h10v6.5H7z"/>'),
};

// =====================================================================
// definições (aspeto e preferências, guardadas neste computador)
// =====================================================================
const ACCENTS = [
  { name: "Terracota", c: "#c46a4a" }, { name: "Sálvia", c: "#5f7a52" }, { name: "Caqui", c: "#2f3a2a" },
  { name: "Lilás", c: "#7b5cd6" }, { name: "Azul", c: "#2f6bd1" }, { name: "Rosa", c: "#c2457a" }, { name: "Âmbar", c: "#b7791f" },
];
const FONT_SIZES = [{ v: 13, n: "Pequena" }, { v: 15, n: "Normal" }, { v: 17, n: "Grande" }, { v: 19, n: "Maior" }];
const DEFAULT_SETTINGS = { theme: "auto", accent: "#c46a4a", fontSize: 15, density: "comfortable", startPage: "home", autoOpen: true };
let SETTINGS = { ...DEFAULT_SETTINGS, ...(() => { try { return JSON.parse(localStorage.getItem("nook.settings") || "{}"); } catch { return {}; } })() };
const darkQuery = window.matchMedia("(prefers-color-scheme: dark)");

function luminance(hex) {
  const m = /^#?([\da-f]{2})([\da-f]{2})([\da-f]{2})$/i.exec(hex || ""); if (!m) return 0;
  const c = [1, 2, 3].map(i => { const v = parseInt(m[i], 16) / 255; return v <= .03928 ? v / 12.92 : ((v + .055) / 1.055) ** 2.4; });
  return .2126 * c[0] + .7152 * c[1] + .0722 * c[2];
}
function applySettings() {
  const r = document.documentElement, dark = SETTINGS.theme === "dark" || (SETTINGS.theme === "auto" && darkQuery.matches);
  r.dataset.theme = dark ? "dark" : "light";
  // em modo escuro, uma cor de destaque muito escura (ex.: caqui) fica ilegível: clareia-a
  let acc = SETTINGS.accent || DEFAULT_SETTINGS.accent;
  if (dark && luminance(acc) < .06) acc = `color-mix(in srgb, ${acc} 45%, #ffffff)`;
  r.style.setProperty("--accent", acc);
  r.style.setProperty("--on-accent", luminance(SETTINGS.accent) > .45 && !dark ? "#1f1d1b" : "#ffffff");
  r.style.setProperty("--fs", SETTINGS.fontSize + "px");
  r.dataset.density = SETTINGS.density;
  if (bridge) bridge.setTheme(SETTINGS.theme === "auto" ? "system" : SETTINGS.theme);
}
function saveSettings(patch) {
  SETTINGS = { ...SETTINGS, ...patch }; localStorage.setItem("nook.settings", JSON.stringify(SETTINGS)); applySettings();
  if (DATA) { renderCharts(); if (CURRENT === "settings") renderSettings(); }
}
darkQuery.addEventListener("change", () => { if (SETTINGS.theme === "auto") { applySettings(); if (DATA) renderCharts(); } });

// =====================================================================
// janelas de confirmação, dicas e pequenos utilitários
// =====================================================================
function modal({ title, body = "", html = "", ok = "OK", cancel = "Cancelar", danger = false, wide = false }) {
  return new Promise(res => {
    const bg = document.createElement("div"); bg.className = "modal-bg";
    bg.innerHTML = `<div class="modal ${wide ? "wide" : ""}" role="dialog"><h3>${esc(title)}</h3>${body ? `<div class="body">${esc(body)}</div>` : ""}${html}
      <div class="btns">${cancel ? `<button data-r="0">${esc(cancel)}</button>` : ""}<button data-r="1" class="${danger ? "primary danger-bg" : "primary"}">${esc(ok)}</button></div></div>`;
    const done = v => { bg.remove(); document.removeEventListener("keydown", key); res(v); };
    const key = e => { if (e.key === "Escape") done(false); if (e.key === "Enter" && !/INPUT|SELECT|TEXTAREA/.test(document.activeElement.tagName)) done(true); };
    bg.addEventListener("click", e => { if (e.target === bg) done(false); const r = e.target.closest("[data-r]"); if (r) done(r.dataset.r === "1"); });
    document.addEventListener("keydown", key);
    $("modalRoot").appendChild(bg); bg.querySelector('[data-r="1"]').focus();
  });
}
const ask = (title, body, ok = "Continuar", danger = false) => modal({ title, body, ok, danger });
const tell = (title, body) => modal({ title, body, cancel: "" });

const tip = $("tip");
function showTip(e, html) { tip.innerHTML = html; tip.classList.add("show"); moveTip(e); }
function moveTip(e) { const w = tip.offsetWidth, h = tip.offsetHeight; let x = e.clientX + 14, y = e.clientY - h - 10; if (x + w > innerWidth - 8) x = e.clientX - w - 14; if (y < 8) y = e.clientY + 16; tip.style.left = x + "px"; tip.style.top = y + "px"; }
function hideTip() { tip.classList.remove("show"); }

const plural = (n, one, many) => `${num(n, 0)} ${n === 1 ? one : many}`;
const pct = v => num(v * 100, 0) + "%";
const stateClass = s => s === "Em produção" ? "acc" : s === "Confirmada" ? "warn" : s === "Pronta" || s === "Entregue" ? "ok" : s === "Cancelada" ? "bad" : "";
const statePill = s => `<span class="pill ${stateClass(s)}">${esc(s || "Sem estado")}</span>`;
const daysAgo = serial => typeof serial === "number" ? Math.floor((Date.now() / 86400000 + 25569) - serial) : null;

// cor aproximada do filamento a partir do nome da cor (só para a bolinha)
const COLOR_WORDS = [
  ["branc", "#f7f7f4"], ["pret", "#1c1c1c"], ["vermelh", "#c62f2f"], ["bordeaux", "#6d1a2a"], ["bordô", "#6d1a2a"], ["azul escur", "#1f3a7a"], ["azul clar", "#7fb2e5"], ["azul", "#2f6bd1"],
  ["verde escur", "#2e5b33"], ["verde clar", "#9bd28a"], ["verde", "#3f9a4a"], ["sálvia", "#8a9a7b"], ["salvia", "#8a9a7b"], ["amarel", "#f2c94c"], ["laranj", "#e8833a"], ["rosa", "#ec8fb5"],
  ["roxo", "#7a4ab8"], ["lilás", "#b89be0"], ["lilas", "#b89be0"], ["cinz", "#8c8c8c"], ["prat", "#c0c4c8"], ["dourad", "#c9a227"], ["ouro", "#c9a227"], ["castanh", "#7a4b2a"],
  ["madeira", "#a8784a"], ["bege", "#e3d3b5"], ["creme", "#f3e9dc"], ["terracot", "#c46a4a"], ["transpar", "linear-gradient(135deg,#fff,#d9e6ef)"], ["mármore", "linear-gradient(135deg,#f3f3f3,#bdbdbd)"],
  ["white", "#f7f7f4"], ["black", "#1c1c1c"], ["red", "#c62f2f"], ["blue", "#2f6bd1"], ["green", "#3f9a4a"], ["yellow", "#f2c94c"], ["orange", "#e8833a"], ["pink", "#ec8fb5"], ["grey", "#8c8c8c"], ["gray", "#8c8c8c"], ["gold", "#c9a227"], ["silver", "#c0c4c8"],
];
function colorOf(m) {
  const t = String(m && m.color || "").toLowerCase(); if (!t) return "var(--soft)";
  const hit = COLOR_WORDS.find(([w]) => t.includes(w)); return hit ? hit[1] : "var(--soft)";
}
// quem pode pagar ou receber: os sócios e, se existir no Excel, a conta do negócio
const payers = () => [...DATA.money.partners.map(p => p.name), ...(DATA.money.account ? [DATA.money.account] : [])];
const dot = m => `<span class="dot" style="background:${colorOf(m)}"></span>`;
// filamentos de uma linha de encomenda, para mostrar: bolinha + código (+ gramas quando há várias cores)
const filsLabel = (o, withGrams) => filsOf(o).filter(f => f.code).map(f => `${dot(matByCode(f.code))} ${esc(f.code)}${withGrams ? ` <span class="muted">${num(f.grams, 1)} g</span>` : ""}`).join(" &nbsp;") || '<span class="pill warn">sem filamento</span>';
const encRef = (field, row) => { const C = DATA.enc; const L = { qty: C.qty, grams: C.fils[0].grams, hours: C.hours, done: C.done || C.doneNew, state: C.state, paid: C.paid, recv: C.recv }[field]; return L + row; };

// =====================================================================
// barra de alterações por guardar
// =====================================================================
function updatePendingBar() {
  $("pendingBar").classList.toggle("hidden", !PENDING.size);
  $("pendingCount").textContent = PENDING.size; $("pendingWord").textContent = PENDING.size === 1 ? "alteração" : "alterações";
  if (bridge) bridge.setPending(PENDING.size);
}
$("btnPendingView").onclick = () => {
  const by = new Map(); for (const ch of PENDING.values()) by.set(ch.desc || `${ch.sheet}!${ch.ref}`, (by.get(ch.desc) || 0) + 1);
  modal({ title: "Alterações por guardar", wide: true, cancel: "", ok: "Fechar",
    html: `<p class="muted small">Ficam guardadas na app até carregar em <b>Guardar no Excel</b>, mesmo que feche a app.</p><div>${[...by].map(([d, n]) => `<div class="list-item"><div class="main">${esc(d)}</div>${n > 1 ? `<span class="pill">${n} células</span>` : ""}</div>`).join("")}</div>` });
};

// =====================================================================
// navegação
// =====================================================================
const PAGES = [
  { id: "home", label: "Início", icon: "home" },
  { id: "orders", label: "Encomendas", icon: "orders" },
  { id: "new", label: "Nova encomenda", icon: "new" },
  { id: "stock", label: "Stock e compras", icon: "stock" },
  { id: "money", label: "Dinheiro", icon: "money" },
  { id: "calc", label: "Calculadora", icon: "calc" },
  { sep: true },
  { id: "data", label: "Dados", icon: "data" },
  { id: "settings", label: "Definições", icon: "settings" },
];
function buildMenu() {
  $("menu").innerHTML = PAGES.map(p => p.sep ? "<hr>" : `<button data-page="${p.id}" title="${p.label}">${ICON[p.icon]}<span>${p.label}</span><em class="count" data-count="${p.id}" hidden></em></button>`).join("");
}
$("menu").addEventListener("click", e => { const b = e.target.closest("button[data-page]"); if (b) showPage(b.dataset.page); });
document.addEventListener("click", e => { const g = e.target.closest("[data-go]"); if (g) showPage(g.dataset.go); });
function showPage(id) {
  if (!PAGES.some(p => p.id === id)) id = "home";
  CURRENT = id; localStorage.setItem("nook.page", id);
  document.querySelectorAll("main > section[data-page]").forEach(s => s.classList.toggle("hidden", s.dataset.page !== id));
  document.querySelectorAll("#menu button").forEach(b => b.classList.toggle("on", b.dataset.page === id));
  if (id === "data") EDIT_KEEP.clear();
  renderPage(id); window.scrollTo(0, 0);
}
function renderPage(id) {
  if (!DATA) return;
  ({ home: renderHome, orders: renderOrders, new: renderNew, stock: renderStock, money: renderMoney, calc: () => { renderOrderPicker(); recalc(); renderSaved(); }, data: renderData, settings: renderSettings })[id]?.();
}
function renderAll() { renderPage(CURRENT); updateCounts(); updatePendingBar(); updateFileInfo(); }
function renderCharts() { if (CURRENT === "home") renderHome(); if (CURRENT === "money") renderMoney(); }
function updateCounts() {
  if (!DATA) return;
  const active = new Set(DATA.orders.filter(o => isWorkState(o.state) && o.qty - orderDone(o) > 0).map(o => o.id)).size;
  const low = stockRows().filter(r => r.status !== "ok").length;
  for (const [k, v] of [["orders", active], ["stock", low]]) { const el = document.querySelector(`[data-count="${k}"]`); if (el) { el.hidden = !v; el.textContent = v; } }
}
const isWorkState = s => !INACTIVE.has(s) && s !== "Orçamento";
function subTabs(segId, attr, onChange) {
  $(segId).addEventListener("click", e => {
    const b = e.target.closest("button[data-sub]"); if (!b) return;
    $(segId).querySelectorAll("button").forEach(x => x.classList.toggle("on", x === b));
    document.querySelectorAll(`[data-${attr}]`).forEach(el => el.classList.toggle("hidden", el.dataset[attr] !== b.dataset.sub));
    onChange && onChange(b.dataset.sub);
  });
}
function openSub(segId, sub) { const b = $(segId).querySelector(`[data-sub="${sub}"]`); if (b) b.click(); }

// =====================================================================
// gráfico de barras (receita e lucro por mês) — um só eixo, duas séries
// =====================================================================
function barChart(el, legendEl, rows, names = ["Receita", "Lucro"], H = 230) {
  el._chart = [legendEl, rows, names, H];
  const W = Math.max(300, Math.round(el.clientWidth || 640)), L = 56, R = 8, T = 10, B = 26;
  const vals = rows.flatMap(r => [r.a, r.b]), max = Math.max(1, ...vals), min = Math.min(0, ...vals);
  const step = niceStep((max - min) / 4), top = Math.ceil(max / step) * step, bot = Math.floor(min / step) * step;
  const y = v => T + (top - v) / (top - bot || 1) * (H - T - B), gw = (W - L - R) / Math.max(1, rows.length);
  const bw = Math.min(26, gw * .28), cols = ["var(--s1)", "var(--s2)"];
  const bar = (x, v, c) => {
    const y0 = y(0), y1 = y(v), h = Math.abs(y1 - y0); if (h < .5) return "";
    const r = Math.min(4, h, bw / 2), up = v >= 0, yt = up ? y1 : y0, yb = up ? y0 : y1;
    const d = up ? `M${x},${yb}V${yt + r}Q${x},${yt} ${x + r},${yt}H${x + bw - r}Q${x + bw},${yt} ${x + bw},${yt + r}V${yb}Z`
                 : `M${x},${yt}V${yb - r}Q${x},${yb} ${x + r},${yb}H${x + bw - r}Q${x + bw},${yb} ${x + bw},${yb - r}V${yt}Z`;
    return `<path d="${d}" style="fill:${c}"/>`;
  };
  let g = "", ticks = "";
  for (let v = bot; v <= top + 1e-9; v += step) ticks += `<line x1="${L}" x2="${W - R}" y1="${y(v)}" y2="${y(v)}"/><text x="${L - 8}" y="${y(v) + 4}" text-anchor="end">${compactEur(v)}</text>`;
  rows.forEach((r, i) => {
    const cx = L + gw * i + gw / 2, x1 = cx - bw - 1, x2 = cx + 1;
    g += bar(x1, r.a, cols[0]) + bar(x2, r.b, cols[1]);
    g += `<text class="lbl" x="${cx}" y="${H - 8}" text-anchor="middle">${esc(r.label)}</text>`;
    g += `<rect class="hit" data-i="${i}" x="${L + gw * i + 2}" y="${T}" width="${gw - 4}" height="${H - T - B}" rx="6"/>`;
  });
  el.innerHTML = `<svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" role="img" aria-label="${names.join(" e ")} por mês"><g class="grid axis">${ticks}</g><line class="zero" x1="${L}" x2="${W - R}" y1="${y(0)}" y2="${y(0)}"/>${g}</svg>`;
  if (legendEl) legendEl.innerHTML = names.map((n, i) => `<span><i style="background:${cols[i]}"></i>${n}</span>`).join("");
  el.querySelectorAll("rect.hit").forEach(h => {
    const r = rows[+h.dataset.i];
    const html = `<b>${esc(r.full || r.label)}</b><div><i style="background:${cols[0]}"></i>${names[0]}: ${eur(r.a)}</div><div><i style="background:${cols[1]}"></i>${names[1]}: ${eur(r.b)}</div>${r.extra || ""}`;
    h.addEventListener("mouseenter", e => showTip(e, html)); h.addEventListener("mousemove", moveTip); h.addEventListener("mouseleave", hideTip);
  });
}
// os gráficos são desenhados ao tamanho real, por isso redesenham-se quando a janela muda
let resizeT = null;
window.addEventListener("resize", () => { clearTimeout(resizeT); resizeT = setTimeout(() => document.querySelectorAll(".chart").forEach(el => { if (el._chart && el.offsetParent) barChart(el, ...el._chart); }), 120); });
function niceStep(raw) { if (raw <= 0) return 1; const p = 10 ** Math.floor(Math.log10(raw)), f = raw / p; return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p; }
const compactEur = v => Math.abs(v) >= 1000 ? num(v / 1000, Math.abs(v) >= 10000 ? 0 : 1) + " mil €" : num(v, 0) + " €";
function monthRows(m, n) {
  const nowK = monthKey(new Date()), rows = [], first = m.months.length ? m.months[0].k : nowK;
  // não mostra meses antes do início da atividade (mas mostra pelo menos 3)
  for (let k = Math.min(nowK - 2, Math.max(nowK - n + 1, first)); k <= nowK; k++) {
    const x = m.months.find(z => z.k === k) || { rev: 0, gross: 0, n: 0 };
    const d = new Date(Math.floor(k / 12), k % 12, 1);
    rows.push({ label: d.toLocaleDateString("pt-PT", { month: "short" }).replace(".", ""), full: monthName(k), a: x.rev, b: x.gross, extra: `<div class="tiny" style="opacity:.75; margin-top:.2rem">${plural(x.n, "encomenda", "encomendas")}</div>` });
  }
  return rows;
}

// =====================================================================
// INÍCIO
// =====================================================================
function renderHome() {
  const s = settings(), m = money(), h = new Date().getHours();
  $("homeHello").textContent = h < 13 ? "Bom dia" : h < 20 ? "Boa tarde" : "Boa noite";
  $("homeDate").textContent = new Date().toLocaleDateString("pt-PT", { weekday: "long", day: "numeric", month: "long" });
  const work = DATA.orders.filter(o => isWorkState(o.state));
  const left = sum(work, o => o.qty - orderDone(o)), hoursLeft = sum(work, o => (o.qty - orderDone(o)) * parseHours(o.hoursText));
  const nowK = monthKey(new Date()), thisM = m.months.find(x => x.k === nowK) || { gross: 0, rev: 0 }, lastM = m.months.find(x => x.k === nowK - 1) || { gross: 0 };
  const unpaidN = m.orders.filter(o => o.unpaid > .004).length, vat = DATA.money.vatLimit ? m.yearRev / DATA.money.vatLimit : 0;
  const diff = thisM.gross - lastM.gross;
  $("homeKpis").innerHTML = `
    <div class="kpi main click" data-go="orders"><div class="k"><span class="ico">${ICON.box}</span>Peças por fazer</div><div class="v">${num(left, 0)}</div><div class="s">${hoursLeft ? "≈ " + fmtHours(hoursLeft) + " de impressora" : "nada em fila"}</div></div>
    <div class="kpi click" data-go="money" data-sub="unpaid"><div class="k"><span class="ico">${ICON.euro}</span>Por receber</div><div class="v">${eur(m.unpaid)}</div><div class="s">${unpaidN ? plural(unpaidN, "encomenda", "encomendas") : "está tudo pago"}</div></div>
    <div class="kpi click" data-go="money"><div class="k"><span class="ico">${ICON.trend}</span>Lucro este mês</div><div class="v" style="${thisM.gross < 0 ? "color:var(--bad)" : ""}">${eur(thisM.gross)}</div><div class="s">${lastM.gross || thisM.gross ? `${eur(Math.abs(diff))} ${diff >= 0 ? "a mais" : "a menos"} que no mês passado` : "receita − custos de produção"}</div></div>
    <div class="kpi click" data-go="money" data-sub="invest"><div class="k"><span class="ico">${ICON.info}</span>Faturação ${DATA.money.year}</div><div class="v">${eur(m.yearRev, 0)}</div>
      <div class="meter ${vat >= 1 ? "bad" : vat >= .8 ? "warn" : ""}" style="margin:.35rem 0 .1rem"><i style="width:${Math.min(100, vat * 100)}%"></i></div><div class="s">${pct(vat)} do limite de isenção de IVA</div></div>`;
  $("homeKpis").querySelectorAll("[data-sub]").forEach(k => k.addEventListener("click", () => setTimeout(() => openSub("monSeg", k.dataset.sub))));
  barChart($("homeChart"), $("homeLegend"), monthRows(m, 6), ["Receita", "Lucro bruto"]);

  // alertas
  const A = [], rows = stockRows();
  for (const r of rows.filter(r => r.status === "bad")) A.push({ lvl: "bad", t: `${r.m.code} não chega para as encomendas`, s: `${matLabel(r.m)} · faltam ${num(-r.free, 0)} g`, go: "stock" });
  const warnRows = rows.filter(r => r.status === "warn");
  if (warnRows.length) A.push({ lvl: "warn", t: `${plural(warnRows.length, "filamento", "filamentos")} abaixo do mínimo`, s: warnRows.slice(0, 3).map(r => r.m.code).join(", ") + (warnRows.length > 3 ? "…" : ""), go: "stock" });
  const readyUnpaid = m.orders.filter(o => o.unpaid > .004 && o.states.every(x => x === "Entregue" || x === "Pronta"));
  if (readyUnpaid.length) A.push({ lvl: "warn", t: `${plural(readyUnpaid.length, "encomenda pronta ou entregue", "encomendas prontas ou entregues")} por pagar`, s: eur(sum(readyUnpaid, o => o.unpaid)), go: "money", sub: "unpaid" });
  const doneNotReady = new Set(DATA.orders.filter(o => isWorkState(o.state) && o.qty > 0 && orderDone(o) >= o.qty).map(o => o.id));
  const fullyDone = [...doneNotReady].filter(id => DATA.orders.filter(o => o.id === id && isWorkState(o.state)).every(o => orderDone(o) >= o.qty));
  if (fullyDone.length) A.push({ lvl: "info", t: `${plural(fullyDone.length, "encomenda", "encomendas")} com tudo impresso`, s: `Pode marcar como Pronta: ${fullyDone.slice(0, 3).join(", ")}`, go: "orders" });
  const old = [...new Set(DATA.orders.filter(o => o.state === "Orçamento" && daysAgo(o.date) > 14).map(o => o.id))];
  if (old.length) A.push({ lvl: "info", t: `${plural(old.length, "orçamento", "orçamentos")} sem resposta há mais de 2 semanas`, s: old.slice(0, 4).join(", "), go: "orders" });
  const noData = DATA.orders.filter(o => isWorkState(o.state) && o.qty - orderDone(o) > 0 && (!sum(filsOf(o), f => f.grams || 0) || !parseHours(o.hoursText)));
  if (noData.length) A.push({ lvl: "warn", t: `${plural(noData.length, "linha", "linhas")} por fazer sem peso ou horas`, s: `O custo e o filamento destas ficam a 0: ${[...new Set(noData.map(o => o.id))].slice(0, 4).join(", ")}`, go: "data", sub: "orders" });
  const tn = DATA.textNums || [];
  if (tn.length) A.push({ lvl: "warn", t: `${plural(tn.length, "número escrito", "números escritos")} como texto no Excel`, s: `O Excel (e a app) contam-nos como 0: ${tn.slice(0, 3).map(x => `${x.where} "${x.text}"`).join(", ")}${tn.length > 3 ? "…" : ""}`, go: "home" });
  const md = DATA.matDupes || [];
  if (md.length) A.push({ lvl: "warn", t: `${plural(md.length, "filamento repetido", "filamentos repetidos")} na aba Materiais`, s: `A app conta só a primeira linha de cada código: ${md.slice(0, 3).map(x => `${x.code} (linha ${x.row}, já está na ${x.first})`).join(", ")}${md.length > 3 ? "…" : ""}`, go: "stock" });
  if (m.noPayer > .004) A.push({ lvl: "warn", t: `Compras sem "Pago por"`, s: `${eur(m.noPayer)} não entram no acerto entre sócios`, go: "stock", sub: "hist" });
  if (m.noRecv > .004) A.push({ lvl: "warn", t: `Encomendas pagas sem "Recebido por"`, s: `${eur(m.noRecv)} não entram no acerto entre sócios`, go: "data", sub: "orders" });
  const noPrice = [...new Set(DATA.orders.filter(o => !NOT_SOLD.has(o.state) && o.state !== "Cancelada" && !(o.price > 0)).map(o => o.id))].filter(id => !DATA.orders.some(o => o.id === id && o.price > 0));
  if (noPrice.length) A.push({ lvl: "warn", t: `${plural(noPrice.length, "encomenda", "encomendas")} sem preço`, s: noPrice.slice(0, 4).join(", "), go: "data", sub: "orders" });
  if (vat >= .8) A.push({ lvl: vat >= 1 ? "bad" : "warn", t: "Perto do limite de isenção de IVA", s: `${eur(m.yearRev)} de ${eur(DATA.money.vatLimit, 0)}`, go: "money", sub: "invest" });
  const icoFor = l => l === "bad" || l === "warn" ? ICON.alert : ICON.info;
  $("homeAlerts").innerHTML = A.length ? A.slice(0, 7).map((a, i) => `<div class="list-item click" data-alert="${i}"><span class="alert-ico ${a.lvl}">${icoFor(a.lvl)}</span><div class="main"><b>${esc(a.t)}</b><span class="small muted">${esc(a.s)}</span></div><span class="muted">${ICON.chev.replace("<svg", '<svg width="16" height="16"')}</span></div>`).join("")
    : `<div class="empty"><span class="alert-ico ok" style="margin:0 auto .6rem">${ICON.check}</span><b>Está tudo em ordem</b>Sem filamento em falta, pagamentos esquecidos ou encomendas paradas.</div>`;
  $("homeAlerts").onclick = e => { const it = e.target.closest("[data-alert]"); if (!it) return; const a = A[+it.dataset.alert]; showPage(a.go); if (a.sub) openSub({ money: "monSeg", stock: "stSeg", data: "edSeg" }[a.go], a.sub); };

  // fila de produção
  const groups = groupOrders(DATA.orders.filter(o => isWorkState(o.state))).filter(g => g.left > 0).sort((a, b) => (a.date || 0) - (b.date || 0));
  $("homeQueue").innerHTML = groups.length ? groups.slice(0, 6).map(g => `<div class="list-item click" data-open-order="${esc(g.id)}">
      <div class="main"><b>${esc(g.id)} · ${esc(g.client)}</b><span class="small muted">${esc(g.products)}</span></div>
      <div style="width:8.5rem; text-align:right" class="small"><span class="bar"><i style="width:${g.qty ? (g.qty - g.left) / g.qty * 100 : 0}%"></i></span><span class="muted">${num(g.qty - g.left, 0)}/${num(g.qty, 0)} · faltam ${fmtHours(g.hoursLeft)}</span></div></div>`).join("")
    + (groups.length > 6 ? `<p class="small muted" style="margin:.6rem 0 0">+ ${plural(groups.length - 6, "encomenda", "encomendas")}</p>` : "")
    : `<div class="empty"><b>Nada por imprimir</b>Todas as encomendas ativas estão feitas.</div>`;

  // filamento
  const shown = rows.filter(r => r.res > .5 || r.status !== "ok").sort((a, b) => ({ bad: 0, warn: 1, ok: 2 }[a.status] - { bad: 0, warn: 1, ok: 2 }[b.status]) || b.res - a.res).slice(0, 6);
  const list = shown.length ? shown : rows.slice().sort((a, b) => b.shelf - a.shelf).slice(0, 6);
  $("homeStock").innerHTML = list.length ? list.map(r => `<div class="list-item"><div class="main"><b>${dot(r.m)} ${esc(r.m.code)} <span class="muted small" style="font-weight:400">${esc(matLabel(r.m))}</span></b>${stockBar(r)}</div>
      <div class="num" style="text-align:right; min-width:6rem"><b>${num(r.free, 0)} g</b><span class="sub-line">livre</span></div></div>`).join("")
    : `<div class="empty"><b>Sem filamentos</b>Registe a primeira compra em Stock e compras.</div>`;
}
function stockBar(r) {
  const scale = Math.max(r.shelf, r.res, r.minG * 2, 1), free = Math.max(0, r.free), res = Math.max(0, Math.min(r.res, r.shelf));
  return `<div class="stockbar" style="margin-top:.4rem" title="Livre ${num(r.free, 0)} g · reservado ${num(r.res, 0)} g · mínimo ${num(r.minG, 0)} g">
    <i class="free ${r.status}" style="width:${free / scale * 100}%"></i><i class="res" style="left:${free / scale * 100}%; width:${res / scale * 100}%"></i>${r.minG ? `<span class="min" style="left:${Math.min(99, r.minG / scale * 100)}%"></span>` : ""}</div>`;
}
document.addEventListener("click", e => { const o = e.target.closest("[data-open-order]"); if (!o) return; OPEN_ORDERS.add(o.dataset.openOrder); ordQuery = ""; $("ordSearch").value = ""; showPage("orders"); setTimeout(() => document.querySelector(`[data-order="${CSS.escape(o.dataset.openOrder)}"]`)?.scrollIntoView({ behavior: "smooth", block: "center" }), 50); });

// =====================================================================
// ENCOMENDAS
// =====================================================================
function groupOrders(list) {
  const s = settings(), map = new Map();
  for (const o of list) {
    if (!map.has(o.id)) map.set(o.id, { id: o.id, client: o.client, date: o.date, lines: [] });
    const done = orderDone(o), hours = parseHours(o.hoursText);
    map.get(o.id).lines.push({ ...o, done, hours, left: o.qty - done, finished: FINISHED.has(o.state), c: lineCost(o, s) });
  }
  return [...map.values()].map(g => ({ ...g, qty: sum(g.lines, l => l.qty), left: sum(g.lines, l => l.left), hoursLeft: sum(g.lines, l => l.left * l.hours),
    cost: sum(g.lines, l => l.qty * l.c.total), rev: sum(g.lines, l => l.qty * l.price), states: [...new Set(g.lines.map(orderState))],
    products: [...new Set(g.lines.map(l => String(l.product).trim()))].join(", ") }));
}
function renderChips() {
  const counts = {}; for (const o of DATA.orders) { const k = orderState(o); (counts[k] ||= new Set()).add(o.id); }
  const states = [...STATES, ...Object.keys(counts).filter(s => !STATES.includes(s))].filter(s => counts[s]);
  $("stateChips").innerHTML = states.map(s => `<button class="chip ${shownStates.has(s) ? "on" : ""}" data-state="${esc(s)}">${esc(s)} · ${counts[s].size}</button>`).join("");
}
$("stateChips").onclick = e => { const s = e.target.dataset.state; if (!s) return; shownStates.has(s) ? shownStates.delete(s) : shownStates.add(s); localStorage.setItem("prod3d.states", JSON.stringify([...shownStates])); renderOrders(); };
$("ordSearch").addEventListener("input", e => { ordQuery = e.target.value.trim().toLowerCase(); renderOrders(); });

function renderOrders() {
  renderChips();
  const s = settings();
  let list = DATA.orders.filter(o => shownStates.has(orderState(o)));
  if (ordQuery) { const ids = new Set(DATA.orders.filter(o => `${o.id} ${o.client} ${o.product} ${filsOf(o).map(f => f.code).join(" ")}`.toLowerCase().includes(ordQuery)).map(o => o.id)); list = DATA.orders.filter(o => ids.has(o.id)); }
  const groups = groupOrders(list).sort((a, b) => (a.date || 0) - (b.date || 0));
  const pieces = sum(groups, g => g.qty), left = sum(groups, g => g.left), hoursLeft = sum(groups, g => g.hoursLeft);
  $("ordStats").innerHTML = `<div><b>${groups.length}</b><span>encomendas</span></div><div><b>${num(left, 0)}</b><span>peças por fazer de ${num(pieces, 0)}</span></div>
    <div><b>${fmtHours(hoursLeft)}</b><span>de impressora em falta</span></div><div><b>${eur(sum(groups, g => g.rev))}</b><span>valor das encomendas</span></div>`;

  // filamento necessário (compacto)
  const need = new Map(); for (const g of groups) for (const l of g.lines) for (const code of new Set(filsOf(l).map(f => f.code).filter(Boolean))) { const v = toUseG(l, code, s); if (v > 0) need.set(code, (need.get(code) || 0) + v); }
  const fil = [...need].map(([code, g]) => { const st = shelfG(code, s); return { code, g, st, m: matByCode(code), ok: !isFinite(st) || st >= g }; }).sort((a, b) => a.ok - b.ok || b.g - a.g);
  const short = fil.filter(f => !f.ok);
  $("ordFilament").innerHTML = fil.length ? `<div class="card"><details ${short.length ? "open" : ""} class="more" style="margin:0"><summary style="margin:0; color:var(--ink); font-size:1rem">
      ${short.length ? `<span class="pill bad">Falta filamento</span> ${plural(short.length, "cor não chega", "cores não chegam")} para as encomendas que ainda não começaram` : `<span class="pill ok">Filamento OK</span> chega para as encomendas que ainda não começaram (${num(sum(fil, f => f.g) / 1000, 2)} kg)`}</summary>
      <div class="tablewrap" style="margin-top:.8rem"><table><thead><tr><th>Filamento</th><th class="num">Falta imprimir</th><th class="num">Na prateleira</th><th class="num"></th></tr></thead><tbody>
      ${fil.map(f => `<tr><td>${dot(f.m)} <b>${esc(f.code)}</b> <span class="muted small">${esc(matLabel(f.m) || "não existe em Materiais")}</span></td><td class="num">${num(f.g, 0)} g</td><td class="num">${isFinite(f.st) ? num(f.st, 0) + " g" : "?"}</td>
        <td class="num">${f.ok ? '<span class="pill ok">Chega</span>' : `<span class="pill bad">Falta ${num(f.g - f.st, 0)} g</span>`}</td></tr>`).join("")}</tbody></table>
      <p class="muted tiny" style="margin:.6rem 0 0">Inclui ${pct(s.fail)} de falha. As encomendas Em produção, Prontas e Entregues já estão descontadas da prateleira (como na aba Materiais).</p></div></details></div>` : "";

  $("ordList").innerHTML = groups.length ? groups.map(g => orderCard(g, s)).join("")
    : `<div class="card empty"><b>Sem encomendas</b>${ordQuery ? "Nenhuma encomenda corresponde à pesquisa." : "Escolha outros estados nos filtros acima."}</div>`;
}
function orderCard(g, s) {
  const done = g.qty - g.left, open = OPEN_ORDERS.has(g.id), allFinished = g.states.every(x => FINISHED.has(x));
  const rows = g.lines.map(l => `<tr class="${l.left === 0 && l.qty > 0 ? "dim" : ""}">
      <td><b>${esc(l.product)}</b><span class="sub-line">${l.c.parts.filter(f => f.code).length > 1 ? filsLabel(l, true) : `${filsLabel(l)} ${esc(matLabel(l.c.m))}`}${l.c.noPrice ? ' <span class="pill bad">sem compras</span>' : ""}</span></td>
      <td class="num">${num(l.qty, 0)}</td>
      <td class="num">${l.finished ? num(l.qty, 0) : `<span class="stepper no-print"><button data-step="-1" data-row="${l.row}" aria-label="Menos">−</button><input type="number" min="0" max="${l.qty}" value="${l.done}" data-done="${l.row}" class="${isPending("Encomendas", "Z" + l.row) ? "changed" : ""}" aria-label="Peças feitas"><button data-step="1" data-row="${l.row}" aria-label="Mais">+</button></span>`}</td>
      <td class="num">${l.left ? `<b>${num(l.left, 0)}</b>` : '<span class="pill ok">Feito</span>'}</td>
      <td class="num cx">${num(l.c.grams, 1)} g</td><td class="num">${l.hours ? fmtHours(l.hours) : "–"}</td>
      <td class="num cx">${eur(l.c.fil, 3)}</td><td class="num cx">${eur(l.c.elec + l.c.wear, 3)}</td>${s.rate ? `<td class="num cx">${eur(l.c.labour, 3)}</td>` : ""}
      <td class="num">${eur(l.c.total)}</td><td class="num">${l.price ? eur(l.price) : '<span class="muted">–</span>'}</td></tr>
      ${l.notes ? `<tr class="dim"><td colspan="12" class="small" style="padding-top:0">📝 ${esc(l.notes)}</td></tr>` : ""}`).join("");
  return `<div class="card order ${open ? "open" : ""}" data-order="${esc(g.id)}">
    <div class="order-head" data-toggle="${esc(g.id)}">
      <span class="chev">${ICON.chev.replace("<svg", '<svg width="16" height="16"')}</span>
      <div class="who"><b>${esc(g.id)} · ${esc(g.client)}</b><span>${fmtDate(g.date)}${g.date && daysAgo(g.date) != null ? ` · há ${plural(daysAgo(g.date), "dia", "dias")}` : ""} · ${esc(g.products)}</span></div>
      <div class="hide-sm">${g.states.map(statePill).join(" ")}</div>
      <div class="prog hide-sm"><span class="bar"><i style="width:${g.qty ? done / g.qty * 100 : 0}%"></i></span>${num(done, 0)} de ${plural(g.qty, "peça", "peças")}</div>
      <div class="small hide-sm" style="color:var(--muted)">${g.left ? "faltam " + fmtHours(g.hoursLeft) : '<span class="pill ok">Tudo feito</span>'}</div>
      <div class="amt">${eur(g.rev)}<span>custo ${eur(g.cost)}</span></div>
    </div>
    <div class="order-body">
      <div class="tablewrap"><table class="lines"><thead><tr><th>Peça</th><th class="num">Qtd</th><th class="num">Feitas</th><th class="num">Faltam</th><th class="num cx">Peso</th><th class="num">Horas</th>
        <th class="num cx">Filamento</th><th class="num cx">Luz e desgaste</th>${s.rate ? '<th class="num cx">Mão-de-obra</th>' : ""}<th class="num">Custo/peça</th><th class="num">Preço/peça</th></tr></thead><tbody>${rows}</tbody></table></div>
      <div class="order-actions no-print">
        <label class="inline small muted">Estado <select data-order-state="${esc(g.id)}"><option value="">Mudar todas as linhas…</option>${EXCEL_STATES.map(x => `<option>${x}</option>`).join("")}</select></label>
        ${g.left === 0 && !allFinished ? `<button class="primary sm" data-ready="${esc(g.id)}">Marcar como Pronta</button>` : ""}
        ${g.left > 0 ? `<button class="sm" data-all-done="${esc(g.id)}">Está tudo feito</button>` : ""}
        <span class="spacer"></span><button class="ghost sm" data-costs>Ver custos detalhados</button>
      </div>
    </div></div>`;
}
$("ordList").addEventListener("click", e => {
  const t = e.target.closest("button, [data-toggle]"); if (!t) return;
  if (t.dataset.toggle != null) { const id = t.dataset.toggle; OPEN_ORDERS.has(id) ? OPEN_ORDERS.delete(id) : OPEN_ORDERS.add(id); t.closest(".order").classList.toggle("open"); return; }
  if (t.dataset.step) { const o = DATA.orders.find(x => x.row === +t.dataset.row); editOrder(o.row, "done", orderDone(o) + +t.dataset.step); afterOrderEdit(o.id); return; }
  if (t.dataset.allDone) { for (const o of DATA.orders.filter(x => x.id === t.dataset.allDone && !FINISHED.has(x.state) && x.state !== "Cancelada")) editOrder(o.row, "done", o.qty); afterOrderEdit(t.dataset.allDone); return; }
  if (t.dataset.ready) { const id = t.dataset.ready; for (const o of DATA.orders.filter(x => x.id === id && !FINISHED.has(x.state) && x.state !== "Cancelada")) editOrder(o.row, "state", "Pronta"); afterOrderEdit(); toast(`${id} marcada como Pronta`); return; }
  if (t.matches("[data-costs]")) { const tb = t.closest(".order").querySelector("table.lines"); tb.classList.toggle("costs"); t.textContent = tb.classList.contains("costs") ? "Esconder custos" : "Ver custos detalhados"; }
});
$("ordList").addEventListener("change", e => {
  const t = e.target;
  if (t.dataset.done) { editOrder(+t.dataset.done, "done", t.value); afterOrderEdit(DATA.orders.find(x => x.row === +t.dataset.done).id); }
  if (t.dataset.orderState) { const v = t.value; if (!v) return; for (const o of DATA.orders.filter(x => x.id === t.dataset.orderState && !o_lockT(x))) editOrder(o.row, "state", v); afterOrderEdit(); toast(`${t.dataset.orderState}: estado mudado para ${v}`); }
});
const o_lockT = o => o.lock && o.lock.state;
function afterOrderEdit(id) { const msg = id ? autoState(id) : ""; renderOrders(); updateCounts(); if (msg) toast(msg, 3500); }
// o estado acompanha as peças feitas: começa uma peça → "Em produção"; tudo feito → "Pronta"
function autoState(id) {
  const ls = DATA.orders.filter(o => o.id === id && o.state !== "Cancelada" && o.state !== "Entregue" && !(o.lock && o.lock.state));
  if (!ls.length) return "";
  const allDone = ls.every(o => o.qty > 0 && orderDone(o) >= o.qty), anyDone = ls.some(o => orderDone(o) > 0);
  if (allDone && ls.some(o => o.state !== "Pronta")) { ls.forEach(o => { if (o.state !== "Pronta") editOrder(o.row, "state", "Pronta"); }); return `${id}: tudo feito, estado passou a Pronta`; }
  const toStart = ls.filter(o => ["", "Sem estado", "Confirmada"].includes(o.state));
  if (anyDone && !allDone && toStart.length) { toStart.forEach(o => editOrder(o.row, "state", "Em produção")); return `${id}: estado passou a Em produção`; }
  return "";
}
$("btnPrint").onclick = () => bridge ? bridge.print() : window.print();

// =====================================================================
// NOVA ENCOMENDA
// =====================================================================
function renderNew() {
  if (NEW_INIT_FOR !== DATA.loadedAt) {
    NEW_INIT_FOR = DATA.loadedAt;
    $("nState").innerHTML = EXCEL_STATES.map(s => `<option ${s === "Confirmada" ? "selected" : ""}>${s}</option>`).join("");
    $("nRecv").innerHTML = `<option value="">—</option>` + payers().map(n => `<option>${esc(n)}</option>`).join("");
    $("nProduct").innerHTML = `<option value="">Escolher do catálogo…</option>` + groupedProducts().map((p, i) => `<option value="${i}">${esc(p.label || p.name)}${p.fils.length > 1 ? ` (${p.fils.length} cores)` : ""}</option>`).join("");
    if (!$("nDate").value) $("nDate").value = todayISO();
  }
  if (!$("nId").dataset.touched || !$("nId").value || DATA.orders.some(o => o.id === $("nId").value)) { $("nId").value = nextOrderId(); delete $("nId").dataset.touched; }
  $("dlClients").innerHTML = (DATA.clients || []).map(c => `<option value="${esc(c.name)}">`).join("");
  renderNewItems(); renderNewPending();
}
function renderNewItems() {
  const mats = DATA.materials.map(m => `<option value="${esc(m.code)}">${esc(m.code)} · ${esc(matLabel(m))}</option>`).join("");
  $("nItems").innerHTML = NEW_ITEMS.length ? NEW_ITEMS.map((it, i) => `
    <div class="item" data-item="${i}">
      <div class="item-top">
        <label class="f">Produto<input data-f="name" value="${esc(it.name)}" placeholder="Nome do produto"></label>
        <label class="f">Qtd<input data-f="qty" type="number" min="1" step="1" value="${it.qty}"></label>
        <label class="f">Preço/un (€)<input data-f="price" type="number" min="0" step="0.01" value="${it.price || ""}" placeholder="0,00"></label>
        <button class="ghost x" data-del-item title="Remover produto">✕</button>
      </div>
      ${it.priceFrom ? `<div class="muted tiny" style="margin-top:.3rem">Preço sugerido pelo ${esc(it.priceFrom)}</div>` : ""}
      <details class="more" ${it.parts.some(p => !p.code) || (it.batch || 1) > 1 ? "open" : ""}><summary>Filamento e tempo de impressão</summary>
      <label class="f" style="max-width:16rem; margin:.4rem 0">Pesos e horas são para quantas peças?<input data-f="batch" type="number" min="1" step="1" value="${it.batch || 1}" title="Ponha o nº de peças que pesou/fatiou juntas (ex.: 12 se o peso é do prato inteiro). A app divide e guarda por peça."></label>
      <div class="tablewrap"><table class="edit"><thead><tr><th>Filamento</th><th class="num">${(it.batch || 1) > 1 ? `g (${it.batch} peças)` : "g por peça"}</th><th class="num">${(it.batch || 1) > 1 ? `Horas (${it.batch} peças)` : "Horas por peça"}</th><th></th></tr></thead><tbody>
      ${it.parts.map((p, j) => `<tr data-part="${j}"><td><select data-f="code"><option value="">Escolher…</option>${mats}</select></td>
        <td class="num"><input class="n" data-f="grams" type="number" min="0" step="any" value="${p.grams || ""}"></td>
        <td class="num">${j === 0 ? `<input class="h" data-f="hours" value="${p.hours ? fmtHours(p.hours) : ""}" placeholder="2h30">` : `<span class="muted tiny">mesmo prato</span>`}</td>
        <td>${it.parts.length > 1 ? `<button class="ghost x sm" data-del-part title="Remover cor">✕</button>` : ""}</td></tr>`).join("")}
      </tbody></table></div><button data-add-part class="sm" style="margin-top:.5rem">+ cor</button></details>
    </div>`).join("") : `<div class="empty" style="padding:1.2rem"><b>Ainda sem produtos</b>Escolha um do catálogo ou junte uma peça livre.</div>`;
  NEW_ITEMS.forEach((it, i) => it.parts.forEach((p, j) => { const sel = $("nItems").querySelector(`[data-item="${i}"] [data-part="${j}"] select`); if (sel) sel.value = p.code; }));
  recalcNew();
}
// os pesos/horas do formulário podem ser de várias peças juntas (it.batch): na aba Encomendas vão sempre por peça
function unitParts(it) { const b = Math.max(1, Math.round(it.batch || 1)), r2 = v => Math.round(v * 100) / 100; return it.parts.map(p => ({ ...p, grams: b > 1 ? r2((p.grams || 0) / b) : p.grams, hours: (p.hours || 0) / b })); }
function newCalc() {
  const s = settings();
  const items = NEW_ITEMS.map(it => {
    const parts = unitParts(it).map((p, j) => ({ ...p, c: pieceCost(p.code, p.grams, j === 0 ? p.hours : 0, 0, s) }));
    const unit = sum(parts, p => p.c.total);
    return { ...it, parts, unit, cost: unit * it.qty, rev: (it.price || 0) * it.qty, hours: (parts[0] ? parts[0].hours || 0 : 0) * it.qty };
  });
  return { s, items, rev: sum(items, i => i.rev), cost: sum(items, i => i.cost), hours: sum(items, i => i.hours) };
}
function recalcNew() {
  const c = newCalc(), profit = c.rev - c.cost, mg = c.rev ? profit / c.rev : 0;
  const need = {}; for (const i of c.items) for (const p of i.parts) if (p.code) need[p.code] = (need[p.code] || 0) + p.c.gUsed * i.qty;
  const fil = Object.entries(need).map(([code, g]) => { const free = shelfG(code, c.s) - reservedG(code, c.s); return { code, g, free, ok: free >= g }; });
  $("nSummary").innerHTML = `
    <div class="kpis" style="grid-template-columns:repeat(2, minmax(0,1fr))">
      <div class="kpi main"><div class="k">Total a cobrar</div><div class="v">${eur(c.rev)}</div><div class="s">${plural(sum(c.items, i => i.qty), "peça", "peças")}</div></div>
      <div class="kpi"><div class="k">Lucro</div><div class="v" style="${profit < 0 ? "color:var(--bad)" : ""}">${eur(profit)}</div><div class="s">margem ${pct(mg)} · ${fmtHours(c.hours)} de impressora</div></div>
    </div>
    ${c.items.length ? `<table style="margin-top:.9rem"><tbody>${c.items.map(i => `<tr><td>${esc(i.name || "Sem nome")} <span class="muted small">× ${i.qty}</span></td><td class="num">${eur(i.rev)}</td><td class="num muted small">custo ${eur(i.cost)}</td></tr>`).join("")}</tbody></table>` : ""}
    ${fil.length ? `<div style="margin-top:.8rem" class="small">${fil.map(f => `<div class="row" style="justify-content:space-between; padding:.2rem 0">${dot(matByCode(f.code))} <span style="flex:1">${esc(f.code)} · ${num(f.g, 0)} g</span>${f.ok ? '<span class="pill ok">Há filamento</span>' : `<span class="pill bad">Faltam ${num(f.g - f.free, 0)} g</span>`}</div>`).join("")}</div>` : ""}`;
  const w = newProblems();
  $("nWarn").innerHTML = w.length ? `<div class="notice warn small">${w.map(esc).join("<br>")}</div>` : "";
  const nc = $("nClient").value.trim(); $("nNewClient").classList.toggle("hidden", !nc || !!findClient(nc));
}
function newProblems() {
  const p = [], id = $("nId").value.trim();
  if (!$("nClient").value.trim()) p.push("Falta o cliente.");
  if (!id) p.push("Falta o nº da encomenda."); else if (DATA.orders.some(o => o.id === id)) p.push(`Já existe uma encomenda ${id}.`);
  if (!$("nDate").value) p.push("Falta a data.");
  if (!NEW_ITEMS.length) p.push("Junte pelo menos um produto.");
  NEW_ITEMS.forEach((it, i) => {
    const n = it.name || `Produto ${i + 1}`;
    if (!it.name.trim()) p.push(`Produto ${i + 1}: falta o nome.`);
    if (!(it.qty > 0)) p.push(`${n}: quantidade inválida.`);
    if (!(it.price > 0)) p.push(`${n}: sem preço (fica a 0 €).`);
    if (it.parts.some(x => !x.code)) p.push(`${n}: escolha o filamento.`);
  });
  return p;
}
$("nItems").addEventListener("input", e => {
  const t = e.target, f = t.dataset.f, box = t.closest("[data-item]"); if (!f || !box) return;
  const it = NEW_ITEMS[+box.dataset.item], tr = t.closest("[data-part]");
  if (tr) { const p = it.parts[+tr.dataset.part]; if (f === "code") p.code = t.value; if (f === "grams") p.grams = toNum(t.value) || 0; if (f === "hours") p.hours = parseHours(t.value); }
  else { if (f === "batch") it.batch = Math.max(1, Math.round(toNum(t.value) || 1)); if (f === "name") it.name = t.value; if (f === "qty") it.qty = Math.max(0, Math.round(toNum(t.value) || 0)); if (f === "price") { it.price = toNum(t.value) || 0; it.priceFrom = ""; } }
  recalcNew();
});
$("nItems").addEventListener("change", e => { if (e.target.dataset.f === "hours") { const tr = e.target.closest("[data-part]"), it = NEW_ITEMS[+e.target.closest("[data-item]").dataset.item]; const h = it.parts[+tr.dataset.part].hours; e.target.value = h ? fmtHours(h) : ""; } if (e.target.dataset.f === "code") recalcNew(); if (e.target.dataset.f === "batch") renderNewItems(); });
$("nItems").addEventListener("click", e => {
  const b = e.target.closest("button"), box = e.target.closest("[data-item]"); if (!box || !b) return;
  const i = +box.dataset.item;
  if (b.matches("[data-del-item]")) NEW_ITEMS.splice(i, 1);
  else if (b.matches("[data-add-part]")) NEW_ITEMS[i].parts.push({ code: "", grams: 0, hours: 0 });
  else if (b.matches("[data-del-part]")) NEW_ITEMS[i].parts.splice(+b.closest("[data-part]").dataset.part, 1);
  else return;
  renderNewItems();
});
$("nAddProduct").onclick = () => {
  const v = $("nProduct").value; if (v === "") { toast("Escolha um produto da lista"); return; }
  const p = groupedProducts()[+v], sp = suggestPrice(p.name);
  const u = p.units || 1, r2 = v => Math.round(v * 100) / 100;
  NEW_ITEMS.push({ name: p.name, qty: 1, price: sp.price, priceFrom: sp.from, batch: u, parts: p.fils.map((f, j) => ({ code: f.code, grams: r2(f.grams), hours: j === 0 ? p.hours : 0 })) });
  $("nProduct").value = ""; renderNewItems();
};
$("nAddFree").onclick = () => { NEW_ITEMS.push({ name: "", qty: 1, price: 0, priceFrom: "", parts: [{ code: "", grams: 0, hours: 0 }] }); renderNewItems(); };
["nId", "nClient", "nDate"].forEach(id => $(id).addEventListener("input", recalcNew));
$("nId").addEventListener("input", () => { $("nId").dataset.touched = "1"; });
function clearNewForm() { NEW_ITEMS = []; ["nClient", "nNotes", "ncName", "ncContact"].forEach(id => $(id).value = ""); $("ncHow").value = ""; $("nPaid").value = ""; $("nRecv").value = ""; }
$("nClear").onclick = async () => { if (NEW_ITEMS.length && !(await ask("Limpar o formulário?", "Os produtos escolhidos saem do formulário.", "Limpar"))) return; clearNewForm(); renderNewItems(); };
$("nSubmit").onclick = async () => {
  const blocking = newProblems().filter(x => !x.includes("sem preço"));
  if (blocking.length) { toast(blocking[0]); return; }
  if (NEW_ITEMS.some(it => !(it.price > 0)) && !(await ask("Há produtos sem preço", "Ficam a 0 € no Excel. Adicionar na mesma?", "Adicionar"))) return;
  const id = $("nId").value.trim(), client = $("nClient").value.trim(), serial = isoToSerial($("nDate").value);
  const state = $("nState").value, paid = $("nPaid").value, recv = $("nRecv").value, notes = $("nNotes").value.trim();
  // cada linha do Excel leva até N cores (colunas Filamento 1…N); se um produto tiver mais cores, continua na linha seguinte
  const C = DATA.enc, per = C.fils.length;
  const lines = NEW_ITEMS.flatMap(it => { const up = unitParts(it), out = []; for (let k = 0; k < up.length; k += per) out.push({ it, up, parts: up.slice(k, k + per), first: k === 0 }); return out; });
  const row = Math.max(DATA.lastOrderRow, ...DATA.orders.map(o => o.row)) + 1, limit = DATA.encFormulaRows || 501;
  if (row + lines.length - 1 > limit) { tell("Sem linhas preparadas", `A aba Encomendas só tem fórmulas até à linha ${limit} e esta encomenda ia até à linha ${row + lines.length - 1}. Estenda as fórmulas no Excel primeiro.`); return; }
  const known = findClient(client);
  lines.forEach(({ it, up, parts, first }, k) => {
    const r = row + k, checks = [C.date, C.id, C.product].map(c => ({ ref: c + r, expect: "" })), desc = `Nova encomenda ${id}: ${it.name}`;
    const h0 = up[0] ? up[0].hours : 0, hoursText = first ? (h0 ? fmtHours(h0) : "0") : "0", price = first ? it.price || 0 : 0;
    const cells = { [C.date]: serial, [C.id]: id, [C.client]: known ? known.name : client, [C.product]: it.name.trim(), [C.qty]: it.qty, [C.hours]: hoursText,
      [C.price]: price, [C.state]: state, [C.paid]: paid, [C.notes]: first ? notes : "", [C.recv]: recv };
    parts.forEach((p, i) => { cells[C.fils[i].code] = p.code; cells[C.fils[i].grams] = p.grams; });
    for (const [col, v] of Object.entries(cells)) if (col && col !== "null" && v !== "" && v != null) stage("Encomendas", col + r, v, null, checks, desc, col + "2");
    const fils = parts.map(p => ({ code: p.code, grams: p.grams }));
    DATA.orders.push({ row: r, date: serial, id, client: cells[C.client], product: cells[C.product], fils, code: fils[0].code, grams: fils[0].grams, qty: it.qty,
      hoursText, labour: 0, state, notes: first ? notes : "", doneX: 0, pack: 0, price, paid, recv, lock: {}, isNew: true });
  });
  if (!known) {
    const cr = Math.max(DATA.clientRows, ...DATA.clients.map(c => c.row)) + 1, checks = [{ ref: "A" + cr, expect: "" }];
    if (cr > (DATA.clientFormulaRows || 302)) tell("Lista de clientes cheia", `A lista de clientes chegou ao fim das fórmulas (linha ${DATA.clientFormulaRows}): o cliente não foi acrescentado à aba Clientes.`);
    else {
      const cells = { A: client, B: $("ncName").value.trim(), C: $("ncContact").value.trim(), D: $("ncHow").value };
      for (const [col, v] of Object.entries(cells)) if (v) stage("Clientes", col + cr, v, null, checks, `Cliente novo: ${client}`, col + "2");
      DATA.clients.push({ row: cr, name: client, contact: cells.C, isNew: true });
    }
  }
  savePending(); clearNewForm(); $("nId").value = "";
  renderAll(); toast(`Encomenda ${id} adicionada. Falta guardar no Excel.`, 3500);
};
function renderNewPending() {
  const by = new Map(); for (const o of DATA.orders.filter(o => o.isNew)) { if (!by.has(o.id)) by.set(o.id, []); by.get(o.id).push(o); }
  $("nPendingCard").classList.toggle("hidden", !by.size);
  $("nPendingList").innerHTML = [...by].map(([id, ls]) => `<div class="list-item"><div class="main"><b>${esc(id)} · ${esc(ls[0].client)}</b><span class="small muted">${[...new Set(ls.map(o => o.product))].map(esc).join(", ")} · ${eur(sum(ls, o => o.qty * o.price))}</span></div>
    <button class="ghost x" data-undo-order="${esc(id)}" title="Retirar">✕</button></div>`).join("");
}
$("nPendingList").addEventListener("click", e => {
  const b = e.target.closest("[data-undo-order]"); if (!b) return; const id = b.dataset.undoOrder;
  const rows = new Set(DATA.orders.filter(o => o.isNew && o.id === id).map(o => o.row));
  for (const [k, ch] of [...PENDING]) if (ch.sheet === "Encomendas" && rows.has(splitRef(ch.ref)[1])) PENDING.delete(k);
  const gone = DATA.orders.filter(o => o.isNew && o.id === id); DATA.orders = DATA.orders.filter(o => !(o.isNew && o.id === id));
  for (const c of DATA.clients.filter(c => c.isNew && gone.some(o => o.client === c.name) && !DATA.orders.some(o => o.client === c.name))) {
    for (const [k, ch] of [...PENDING]) if (ch.sheet === "Clientes" && splitRef(ch.ref)[1] === c.row) PENDING.delete(k);
    DATA.clients = DATA.clients.filter(x => x !== c);
  }
  savePending(); renderAll(); toast(`Encomenda ${id} retirada`);
});

// =====================================================================
// STOCK E COMPRAS
// =====================================================================
subTabs("stSeg", "stsub");
$("btnNewPurchase").onclick = () => openSub("stSeg", "buy");
function renderStock() {
  if (ST_INIT_FOR !== DATA.loadedAt) {
    ST_INIT_FOR = DATA.loadedAt;
    $("pcPayer").innerHTML = `<option value="">—</option>` + payers().map(n => `<option>${esc(n)}</option>`).join("");
    if (!$("pcDate").value) $("pcDate").value = todayISO();
  }
  const cur = $("pcCode").value;
  $("pcCode").innerHTML = `<option value="">Escolher…</option>` + DATA.materials.map(m => `<option value="${esc(m.code)}">${esc(m.code)} · ${esc(matLabel(m))}</option>`).join("") +
    `<option value="__new">+ Filamento novo…</option><option value="__other">Outro artigo (bico, placa, peças…)</option>`;
  $("pcCode").value = [...$("pcCode").options].some(o => o.value === cur) ? cur : "";
  $("dlSuppliers").innerHTML = [...new Set([...DATA.purchases.map(p => p.supplier), ...DATA.materials.map(m => m.supplier)].filter(Boolean))].map(x => `<option value="${esc(x)}">`).join("");
  const rows = stockRows(), q = $("stSearch").value.trim().toLowerCase(), low = $("stOnlyLow").checked;
  const shown = rows.filter(r => (!low || r.status !== "ok") && (!q || `${r.m.code} ${matLabel(r.m)}`.toLowerCase().includes(q)))
    .sort((a, b) => ({ bad: 0, warn: 1, ok: 2 }[a.status] - { bad: 0, warn: 1, ok: 2 }[b.status]) || a.m.code.localeCompare(b.m.code));
  const value = sum(rows, r => r.avg != null ? Math.max(0, r.shelf) / r.kgG * r.avg : 0), toBuy = rows.filter(r => r.status !== "ok");
  $("stKpis").innerHTML = `
    <div class="kpi"><div class="k"><span class="ico">${ICON.stock}</span>Na prateleira</div><div class="v">${num(sum(rows, r => Math.max(0, r.shelf)) / 1000, 1)} kg</div><div class="s">${plural(rows.length, "filamento", "filamentos")} · vale ${eur(value)}</div></div>
    <div class="kpi ${toBuy.length ? "main" : ""} click" id="kpiToBuy"><div class="k"><span class="ico">${ICON.alert}</span>Para repor</div><div class="v">${toBuy.length}</div><div class="s">${rows.filter(r => r.status === "bad").length} já não chegam para as encomendas</div></div>
    <div class="kpi"><div class="k"><span class="ico">${ICON.euro}</span>Gasto em compras</div><div class="v">${eur(sum(DATA.purchases, p => p.total))}</div><div class="s">${plural(DATA.purchases.length, "compra", "compras")}</div></div>`;
  $("kpiToBuy").onclick = () => { $("stOnlyLow").checked = true; openSub("stSeg", "fil"); renderStock(); };
  $("stTable").innerHTML = shown.length ? `<table><thead><tr><th>Filamento</th><th style="width:28%">Disponível</th><th class="num">Livre</th><th class="num">Na prateleira</th><th></th><th class="num">Último preço</th><th class="no-print"></th></tr></thead><tbody>` +
    shown.map(r => `<tr><td>${dot(r.m)} <b>${esc(r.m.code)}</b>${r.m.isNew ? ` <span class="pill warn">novo</span>` : ""}<span class="sub-line">${esc(matLabel(r.m))}</span></td>
      <td>${stockBar(r)}<span class="sub-line" style="margin-top:.25rem">${r.res > .5 ? `${num(r.res, 0)} g reservados` : "nada reservado"}${r.minG ? ` · mínimo ${num(r.minG, 0)} g` : ""}</span></td>
      <td class="num"><b>${num(r.free, 0)} g</b></td><td class="num">${num(r.shelf, 0)} g<span class="sub-line">${num(r.shelf / r.kgG, 2)} bobines</span></td>
      <td><span class="pill ${r.status}">${r.status === "bad" ? "Falta" : r.status === "warn" ? "Repor" : "OK"}</span></td>
      <td class="num">${r.last ? eur(r.last.price) + `<span class="sub-line">${fmtDate(r.last.date)}</span>` : `<span class="muted small">sem compras</span>`}</td>
      <td class="no-print"><button class="sm" data-buy="${esc(r.m.code)}">Comprar</button></td></tr>`).join("") + `</tbody></table>`
    : `<div class="empty"><b>Nada para mostrar</b>${low ? "Não há filamentos para repor." : "Nenhum filamento encontrado."}</div>`;
  const hist = DATA.purchases.slice().sort((a, b) => (b.date || 0) - (a.date || 0) || (b.row || 1e9) - (a.row || 1e9));
  $("stHistory").innerHTML = hist.length ? `<table><thead><tr><th>Data</th><th>Artigo</th><th>Fornecedor</th><th class="num">Qtd</th><th class="num">Preço</th><th class="num">Total</th><th>Pago por</th><th></th></tr></thead><tbody>` +
    hist.slice(0, 100).map(p => `<tr ${p.isNew ? `style="background:var(--edit)"` : ""}><td>${fmtDate(p.date)}</td><td>${dot(matByCode(p.code))} <b>${esc(p.code)}</b> <span class="muted small">${esc(matLabel(matByCode(p.code)) || p.name)}</span></td><td>${esc(p.supplier)}</td>
      <td class="num">${num(p.qty, 0)}</td><td class="num">${eur(p.price)}</td><td class="num">${eur(p.total)}</td><td>${esc(p.payer) || `<span class="pill warn">falta</span>`}</td>
      <td>${p.isNew ? `<button class="ghost x sm" data-undo-buy="${p.newId}" title="Retirar">✕</button>` : ""}</td></tr>`).join("") + `</tbody></table>` : `<div class="empty"><b>Sem compras</b></div>`;
  const news = DATA.purchases.filter(p => p.isNew);
  $("pcPending").innerHTML = news.length ? news.map(p => `<div class="list-item"><div class="main"><b>${esc(p.code)} · ${num(p.qty, 0)} × ${eur(p.price)}</b><span class="small muted">${fmtDate(p.date)} · ${esc(p.supplier) || "sem fornecedor"} · ${esc(p.payer) || "sem pagador"}</span></div><button class="ghost x" data-undo-buy="${p.newId}" title="Retirar">✕</button></div>`).join("")
    : `<p class="muted small" style="margin:0">Nenhuma. As compras que registar aparecem aqui até guardar no Excel.</p>`;
  updatePurchaseForm();
}
function updatePurchaseForm() {
  const v = $("pcCode").value;
  $("pcNewMat").classList.toggle("hidden", v !== "__new"); $("pcOther").classList.toggle("hidden", v !== "__other");
  if (v === "__new" && !$("nmCode").dataset.touched) $("nmCode").value = nextMatCode($("nmType").value);
  const m = matByCode(v), qty = Math.max(0, Math.round(toNum($("pcQty").value) || 0)), price = toNum($("pcPrice").value) || 0;
  let info = qty && price ? `Total: <b>${eur(qty * price)}</b>` : "";
  if (m) { const mx = priceFor(m.code, "max"); if (mx != null && price > mx) info += ` <span class="pill warn">acima do preço mais alto pago (${eur(mx)})</span>`; }
  $("pcInfo").innerHTML = info;
}
$("pcCode").addEventListener("change", updatePurchaseForm);
["pcQty", "pcPrice"].forEach(id => $(id).addEventListener("input", updatePurchaseForm));
$("nmType").addEventListener("input", () => { if (!$("nmCode").dataset.touched) $("nmCode").value = nextMatCode($("nmType").value); });
$("nmCode").addEventListener("input", () => { $("nmCode").dataset.touched = "1"; });
$("stSearch").addEventListener("input", renderStock);
$("stOnlyLow").addEventListener("change", renderStock);
$("stTable").addEventListener("click", e => {
  const b = e.target.closest("[data-buy]"); if (!b) return; const code = b.dataset.buy;
  openSub("stSeg", "buy");
  $("pcCode").value = code; const m = matByCode(code), last = DATA.purchases.filter(p => p.code === code).sort((a, b) => (a.date || 0) - (b.date || 0)).at(-1);
  if (last) { $("pcSupplier").value = last.supplier; $("pcPrice").value = last.price; } else if (m) $("pcSupplier").value = m.supplier;
  updatePurchaseForm(); $("pcQty").focus();
});
$("pcAdd").onclick = () => {
  const v = $("pcCode").value, qty = Math.round(toNum($("pcQty").value) || 0), price = toNum($("pcPrice").value), date = $("pcDate").value;
  if (!v) { toast("Escolha o filamento ou artigo"); return; }
  if (!date) { toast("Falta a data"); return; }
  if (!(qty > 0)) { toast("Quantidade inválida"); return; }
  if (!(price >= 0) || !isFinite(price)) { toast("Falta o preço"); return; }
  let code = v;
  if (v === "__other") { code = $("pcOtherCode").value.trim(); if (!code) { toast("Escreva o código do artigo"); return; } }
  if (v === "__new") {
    code = $("nmCode").value.trim().toUpperCase();
    if (!code || !$("nmColor").value.trim()) { toast("O filamento novo precisa de código e cor"); return; }
    if (matByCode(code)) { toast(`Já existe o código ${code}`); return; }
    if (DATA.materials.filter(m => m.isNew).length >= (DATA.stockInfo.matFreeRows || []).length) { tell("Sem linhas preparadas", "A aba Materiais não tem mais linhas com fórmulas. Estenda as fórmulas no Excel primeiro."); return; }
    DATA.materials.push({ code, type: $("nmType").value.trim() || "PLA", brand: $("nmBrand").value.trim(), color: $("nmColor").value.trim(), kg: toNum($("nmKg").value) || 1,
      minStock: toNum($("nmMin").value), supplier: $("pcSupplier").value.trim(), isNew: true });
  }
  const room = purchaseRoom(); if (room) { if (v === "__new") DATA.materials = DATA.materials.filter(m => !(m.isNew && m.code === code && !DATA.purchases.some(x => x.code === m.code))); tell("Não dá para acrescentar a compra", room); return; }
  const newId = Date.now() + Math.random();
  DATA.purchases.push({ newId, code, date: isoToSerial(date), qty, price, total: qty * price, payer: $("pcPayer").value, supplier: $("pcSupplier").value.trim(), notes: $("pcNotes").value.trim(),
    name: v === "__other" ? $("pcOtherDesc").value.trim() : "", other: v === "__other", desc: v === "__other" ? $("pcOtherDesc").value.trim() : "", isNew: true });
  syncStockStaging(); savePending();
  ["pcPrice", "pcNotes", "pcOtherCode", "pcOtherDesc", "nmBrand", "nmColor"].forEach(id => $(id).value = ""); $("pcQty").value = 1; delete $("nmCode").dataset.touched;
  $("pcCode").value = "";
  renderAll(); toast(`Compra de ${code} adicionada. Falta guardar no Excel.`, 3500);
};
document.addEventListener("click", e => {
  const b = e.target.closest("[data-undo-buy]"); if (!b) return;
  const p = DATA.purchases.find(x => x.isNew && String(x.newId) === b.dataset.undoBuy); if (!p) return;
  DATA.purchases = DATA.purchases.filter(x => x !== p);
  DATA.materials = DATA.materials.filter(m => !(m.isNew && m.code === p.code && !DATA.purchases.some(x => x.code === m.code)));
  syncStockStaging(); savePending(); renderAll(); toast("Compra retirada");
});

// =====================================================================
// DINHEIRO
// =====================================================================
subTabs("monSeg", "monsub", sub => { if (sub === "sum" && $("monChart")._chart) barChart($("monChart"), ...$("monChart")._chart); });
function renderMoney() {
  const m = money(), M = DATA.money, vat = M.vatLimit ? m.yearRev / M.vatLimit : 0, rec = m.investTotal ? Math.max(0, m.net) / m.investTotal : 0;
  const unpaidOrders = m.orders.filter(o => o.unpaid > .004).sort((a, b) => (a.d || 0) - (b.d || 0));
  $("monKpis").innerHTML = `
    <div class="kpi main click" data-msub="unpaid"><div class="k"><span class="ico">${ICON.euro}</span>Por receber</div><div class="v">${eur(m.unpaid)}</div><div class="s">${unpaidOrders.length ? plural(unpaidOrders.length, "encomenda", "encomendas") : "está tudo pago"}</div></div>
    <div class="kpi"><div class="k"><span class="ico">${ICON.trend}</span>Lucro bruto</div><div class="v" style="${m.soldProfit < 0 ? "color:var(--bad)" : ""}">${eur(m.soldProfit)}</div><div class="s">margem ${m.soldRev ? pct(m.soldProfit / m.soldRev) : "0%"} sobre ${eur(m.soldRev, 0)} vendidos</div></div>
    <div class="kpi"><div class="k"><span class="ico">${ICON.check}</span>Lucro líquido</div><div class="v" style="${m.net < 0 ? "color:var(--bad)" : ""}">${eur(m.net)}</div><div class="s">depois de custos fixos e testes</div></div>
    <div class="kpi click" data-msub="invest"><div class="k"><span class="ico">${ICON.box}</span>Investimento recuperado</div><div class="v">${pct(rec)}</div><div class="meter ok" style="margin:.35rem 0 .1rem"><i style="width:${Math.min(100, rec * 100)}%"></i></div><div class="s">faltam ${eur(Math.max(0, m.investTotal - m.net))}</div></div>`;
  $("monKpis").querySelectorAll("[data-msub]").forEach(k => k.onclick = () => openSub("monSeg", k.dataset.msub));
  $("monNotes").innerHTML = vat >= .8 ? `<div class="notice ${m.yearRev > M.vatLimit ? "bad" : "warn"}">A faturação de ${M.year} está em ${pct(vat)} do limite de isenção de IVA (art. 53.º).</div>` : "";

  // resumo mensal
  const ms = m.months.filter(x => x.n || x.tests || x.fixed);
  barChart($("monChart"), $("monLegend"), monthRows(m, Math.min(12, Math.max(6, ms.length))), ["Receita", "Lucro bruto"], 280);
  $("monMonths").innerHTML = ms.length ? `<table><thead><tr><th>Mês</th><th class="num">Enc.</th><th class="num">Receita</th><th class="num">Custos</th><th class="num">Lucro bruto</th><th class="num">Fixos + testes</th><th class="num">Lucro líquido</th></tr></thead><tbody>` +
    ms.slice().reverse().map(x => `<tr><td>${monthName(x.k)}</td><td class="num">${x.n}</td><td class="num">${eur(x.rev)}</td><td class="num">${eur(x.cost)}</td><td class="num">${eur(x.gross)}<span class="sub-line">${x.rev ? pct(x.gross / x.rev) : "–"}</span></td>
      <td class="num">${eur(x.fixed + x.tests)}</td><td class="num" style="${x.net < 0 ? "color:var(--bad)" : ""}"><b>${eur(x.net)}</b></td></tr>`).join("") +
    `<tr class="total"><td>Total</td><td class="num">${sum(ms, x => x.n)}</td><td class="num">${eur(sum(ms, x => x.rev))}</td><td class="num">${eur(sum(ms, x => x.cost))}</td><td class="num">${eur(m.gross)}</td><td class="num">${eur(m.fixedAll + m.testsAll)}</td><td class="num">${eur(m.net)}</td></tr></tbody></table>` : `<div class="empty"><b>Sem vendas com data</b></div>`;

  // por receber
  const who = payers();
  $("monUnpaid").innerHTML = unpaidOrders.length ? `<table><thead><tr><th>Encomenda</th><th>Estado</th><th class="num">Valor</th><th class="no-print">Quem recebeu</th><th class="no-print"></th></tr></thead><tbody>` +
    unpaidOrders.map(o => `<tr data-oid="${esc(o.id)}"><td><b>${esc(o.id)} · ${esc(o.client)}</b><span class="sub-line">${o.d ? o.d.toLocaleDateString("pt-PT") : ""}${o.paid === "Parcial" ? " · pago em parte" : ""}</span></td>
      <td>${o.states.map(statePill).join(" ")}</td><td class="num"><b>${eur(o.unpaid)}</b></td>
      <td class="no-print"><select data-recv><option value="">Escolher…</option>${who.map(n => `<option>${esc(n)}</option>`).join("")}</select></td>
      <td class="no-print"><button class="sm primary" data-pay>Marcar como pago</button></td></tr>`).join("") +
    `<tr class="total"><td colspan="2">Total</td><td class="num">${eur(m.unpaid)}</td><td></td><td></td></tr></tbody></table>`
    : `<div class="empty"><span class="alert-ico ok" style="margin:0 auto .6rem">${ICON.check}</span><b>Está tudo pago</b></div>`;

  // sócios
  const P = m.partners;
  $("monPartners").innerHTML = P.length ? `<h2 style="font-size:1rem; margin:0 0 .6rem">Acerto entre sócios</h2><table><thead><tr><th>Sócio</th><th class="num">Parte</th><th class="num">Pagou</th><th class="num">Saldo posto</th><th class="num">Parte que lhe cabe</th><th class="num">Acerto</th></tr></thead><tbody>` +
    P.map(p => `<tr><td><b>${esc(p.name)}</b></td><td class="num">${pct(p.pct)}</td>
      <td class="num">${eur(p.paid)}<span class="sub-line">filamento ${eur(p.fil, 0)} · equipamento ${eur(p.eq, 0)} · outras ${eur(p.other, 0)}</span></td>
      <td class="num">${eur(p.net)}<span class="sub-line">recebeu ${eur(p.got, 0)} · deu ${eur(p.gave, 0)} · levantou ${eur(p.took, 0)}</span></td><td class="num">${eur(p.share)}</td>
      <td class="num">${Math.abs(p.diff) < .005 ? `<span class="pill ok">Acertado</span>` : `<span class="pill ${p.diff > 0 ? "ok" : "warn"}">${p.diff > 0 ? "Tem a receber" : "Tem a pagar"} ${eur(Math.abs(p.diff))}</span>`}</td></tr>`).join("") +
    `</tbody></table><p class="muted tiny" style="margin:.7rem 0 0">Saldo posto = o que pagou − o que recebeu de clientes + o que deu (transferências e dinheiro passado para a conta) − o que levantou. Igual à aba Sócios do Excel.</p>`
    : `<div class="empty"><b>Sem sócios</b>Não encontrei a lista de sócios na aba Parâmetros.</div>`;
  const Hd = m.holders || [];
  $("monHolders").innerHTML = Hd.length ? `<table><thead><tr><th>Quem tem</th><th class="num">Recebeu</th><th class="num">Pagou</th><th class="num">Transferências</th><th class="num">Lucros levantados</th><th class="num">Tem em mão</th></tr></thead><tbody>` +
    Hd.map(h => `<tr><td><b>${esc(h.name)}</b>${h.isAccount ? ' <span class="pill acc">conta</span>' : ""}</td><td class="num">${eur(h.rec)}</td><td class="num">${eur(h.out)}</td><td class="num">${eur(h.tr)}</td><td class="num">${eur(h.wd)}</td>
      <td class="num" style="${h.hand < -0.004 ? "color:var(--bad)" : ""}"><b>${eur(h.hand)}</b></td></tr>`).join("") +
    `<tr class="total"><td>Total</td><td class="num">${eur(sum(Hd, h => h.rec))}</td><td class="num">${eur(sum(Hd, h => h.out))}</td><td class="num">${eur(sum(Hd, h => h.tr))}</td><td class="num">${eur(sum(Hd, h => h.wd))}</td><td class="num">${eur(sum(Hd, h => h.hand))}</td></tr></tbody></table>
    <p class="muted tiny" style="margin:.7rem 0 0">Valores negativos são dinheiro que a pessoa adiantou do bolso. Igual ao quadro "Dinheiro do negócio" do Resumo.</p>` : "";
  const tp = m.toPass || [];
  $("monToPass").innerHTML = tp.length ? `<h2 style="font-size:1rem; margin:0 0 .6rem">Recebido por um sócio e ainda não passado para a conta</h2><table><thead><tr><th>Encomenda</th><th>Quem recebeu</th><th class="num">Valor</th><th class="no-print"></th></tr></thead><tbody>` +
    tp.map(l => `<tr><td><b>${esc(l.o.id)}</b> · ${esc(l.o.product)}<span class="sub-line">${esc(l.o.client)}</span></td><td>${esc(l.o.recv)}</td><td class="num">${eur(l.rev)}</td>
      <td class="no-print"><button class="sm" data-pass="${l.o.row}">Já passou para a conta</button></td></tr>`).join("") + `</tbody></table>` : "";
  $("monToPassCard").classList.toggle("hidden", !tp.length);
  const pn = [];
  if (m.noPayer > .004) pn.push(`<div class="notice warn">Compras sem "Pago por": ${eur(m.noPayer)} não entram no acerto.</div>`);
  if (m.noRecv > .004) pn.push(`<div class="notice warn">Encomendas pagas sem "Recebido por": ${eur(m.noRecv)} não entram no acerto.</div>`);
  if (m.notes.length) pn.push(`<details class="more"><summary>Diferenças em relação à aba Sócios do Excel (${m.notes.length})</summary><ul class="small muted" style="margin:.3rem 0 0; padding-left:1.2rem">${m.notes.map(n => `<li>${esc(n)}</li>`).join("")}</ul></details>`);
  $("monPartnerNotes").innerHTML = pn.join("");

  // por encomenda
  const os = m.orders.slice().sort((a, b) => (b.d || 0) - (a.d || 0));
  $("monOrders").innerHTML = os.length ? `<table><thead><tr><th>Encomenda</th><th>Estado</th><th class="num">Receita</th><th class="num">Custo</th><th class="num">Lucro</th><th class="num">Margem</th><th>Pago</th></tr></thead><tbody>` +
    os.map(o => { const mg = o.rev ? o.profit / o.rev : 0; return `<tr><td><b>${esc(o.id)} · ${esc(o.client)}</b><span class="sub-line">${o.d ? o.d.toLocaleDateString("pt-PT") : ""}</span></td>
      <td>${o.states.map(statePill).join(" ")}</td><td class="num">${eur(o.rev)}</td><td class="num">${eur(o.cost)}</td>
      <td class="num" style="${o.profit < 0 ? "color:var(--bad)" : ""}">${eur(o.profit)}</td><td class="num"><span class="pill ${mg < 0 ? "bad" : mg < .3 ? "warn" : "ok"}">${pct(mg)}</span></td>
      <td>${o.paid === "Sim" ? `<span class="pill ok">Sim</span> <span class="tiny muted">${esc(o.recv.join(", "))}</span>` : o.paid === "Parcial" ? `<span class="pill warn">Parcial</span>` : `<span class="pill">${o.paid || "—"}</span>`}</td></tr>`; }).join("") + `</tbody></table>`
    : `<div class="empty"><b>Sem encomendas</b></div>`;

  // investimento e IVA
  $("monInvest").innerHTML = `<div class="card"><h2>Investimento</h2><table><tbody>${M.invest.map(i => `<tr><td>${esc(i.label)}<span class="sub-line">${esc(i.payer)}</span></td><td class="num">${eur(i.value)}</td></tr>`).join("")}
      <tr class="total"><td>Total investido</td><td class="num">${eur(m.investTotal)}</td></tr></tbody></table>
      <div class="small" style="margin-top:1rem">Recuperado: <b>${eur(Math.max(0, m.net))}</b> de ${eur(m.investTotal)}</div><div class="meter ok" style="margin-top:.4rem"><i style="width:${Math.min(100, rec * 100)}%"></i></div></div>
    <div class="card"><h2>Isenção de IVA (art. 53.º)</h2>
      <div class="small">Faturação ${M.year}: <b>${eur(m.yearRev)}</b> de ${eur(M.vatLimit, 0)}</div>
      <div class="meter ${vat >= 1 ? "bad" : vat >= .8 ? "warn" : ""}" style="margin:.4rem 0 1rem"><i style="width:${Math.min(100, vat * 100)}%"></i></div>
      <p class="small muted">Contam as encomendas vendidas (sem Orçamento nem Cancelada) com data em ${M.year}. Limite de tolerância: ${eur(M.vatTol, 0)}.</p>
      <p class="small muted" style="margin-bottom:0">Custos fixos mensais: ${eur(M.fixedMonthly)} (aba Parâmetros).</p></div>`;
}
document.querySelector('[data-page="money"]').addEventListener("click", e => {
  const b = e.target.closest("[data-pass]"); if (!b) return;
  editOrder(+b.dataset.pass, "passed", "Sim"); renderMoney(); toast("Marcado como passado para a conta do negócio");
});
$("monUnpaid").addEventListener("click", e => {
  if (!e.target.matches("[data-pay]")) return;
  const tr = e.target.closest("tr"), id = tr.dataset.oid, who = tr.querySelector("[data-recv]").value;
  if (!who) { toast("Escolha primeiro quem recebeu o dinheiro"); tr.querySelector("[data-recv]").focus(); return; }
  for (const o of DATA.orders.filter(x => x.id === id && x.state !== "Cancelada" && x.paid !== "Sim")) { editOrder(o.row, "paid", "Sim"); editOrder(o.row, "recv", who); }
  renderMoney(); toast(`${id} marcada como paga a ${who}`);
});

// =====================================================================
// CALCULADORA
// =====================================================================
function renderOrderPicker() {
  const sel = $("pOrder"), cur = sel.value, plates = activePlates();
  const byOrder = new Map(); for (const p of plates) { if (!byOrder.has(p.id)) byOrder.set(p.id, []); byOrder.get(p.id).push(p); }
  sel.innerHTML = `<option value="">${plates.length ? "Escolher peça…" : "Não há encomendas ativas"}</option>` +
    [...byOrder].map(([id, ps]) => `<optgroup label="${esc(id)} · ${esc(ps[0].client)}">` + ps.map(p => `<option value="${p.key}">${esc(p.name)} · faltam ${p.left}</option>`).join("") + `</optgroup>`).join("");
  if (plates.some(p => String(p.key) === cur)) sel.value = cur; else $("pOrderInfo").textContent = "";
  const curP = $("pExisting").value;
  $("pExisting").innerHTML = `<option value="">—</option>` + groupedProducts().map((p, i) => `<option value="${i}">${esc(p.label || p.name)}${p.fils.length > 1 ? ` (${p.fils.length} cores)` : ""}</option>`).join("");
  $("pExisting").value = curP;
  if (!$("filaments").children.length) addFilRow();
}
function loadOrderPlate(key) {
  const p = activePlates().find(x => x.key === key); if (!p) return;
  const first = p.lines[0];
  $("pName").value = `${p.id} · ${p.name}`; $("pUnits").value = 1; $("pHours").value = p.hours ? fmtHours(p.hours) : "";
  $("pLabour").value = first.labour || ""; $("pSize").value = "";
  $("filaments").innerHTML = ""; p.lines.flatMap(filsOf).forEach(f => addFilRow(f.code || "", f.grams || ""));
  $("oUnits").value = p.left; $("pExisting").value = "";
  $("pOrderInfo").textContent = `${p.client} · valores por peça da aba Encomendas · faltam ${p.left} de ${first.qty}`;
  recalc();
}
function addFilRow(code = "", grams = "") {
  const row = document.createElement("div"); row.className = "filrow";
  row.innerHTML = `<div class="row" style="align-items:flex-end; padding:.5rem 0; border-bottom:1px dashed var(--line)">
    <label class="f" style="flex:1; min-width:12rem">Filamento<select class="fCode"><option value="">Escolher…</option>${DATA.materials.map(m => `<option value="${esc(m.code)}">${esc(m.code)} · ${esc(matLabel(m))}</option>`).join("")}</select></label>
    <label class="f" style="width:7rem">Gramas<input class="fGrams" type="number" min="0" step="0.01" placeholder="0"></label>
    <button class="ghost x" title="Remover">✕</button></div><div class="filinfo small muted" style="padding:.3rem 0 .2rem"></div>`;
  row.querySelector(".fCode").value = code; row.querySelector(".fGrams").value = grams;
  row.querySelector("button").onclick = () => { row.remove(); if (!$("filaments").children.length) addFilRow(); recalc(); };
  row.addEventListener("input", recalc); row.addEventListener("change", recalc);
  $("filaments").appendChild(row);
}
const readFils = () => [...$("filaments").children].map(r => ({ code: r.querySelector(".fCode").value, grams: toNum(r.querySelector(".fGrams").value) || 0, el: r }));
function compute() {
  const s = settings(), units = Math.max(1, Math.round(val("pUnits")) || 1), hours = parseHours($("pHours").value), labourMin = val("pLabour");
  const fils = readFils().map(f => ({ ...f, ...pieceCost(f.code, f.grams, 0, 0, s) }));
  const fil = sum(fils, f => f.fil), machine = pieceCost("", 0, hours, labourMin, s);
  const plate = fil + machine.elec + machine.wear + machine.labour;
  return { s, units, hours, labourMin, fils, fil, elec: machine.elec, wear: machine.wear, labour: machine.labour, plate, piece: plate / units };
}
function recalc() {
  if (!DATA || !$("filaments").children.length) return;
  const c = compute(), u = c.units;
  $("calcParamsInfo").textContent = `${c.s.machine ? `Máquina ${eur(c.s.wear, 3)}/h` : `Luz ${eur(elecPerHour(c.s), 4)}/h + desgaste ${eur(c.s.wear, 3)}/h`} · falha ${pct(c.s.fail)} · preço do filamento: ${({ max: "mais alto pago", last: "última compra", avg: "médio" })[c.s.basis]}. Muda em Dados e Definições.`;
  for (const f of c.fils) {
    const info = f.el.querySelector(".filinfo");
    if (!f.m) { info.innerHTML = ""; continue; }
    if (f.bob == null) { info.innerHTML = `<span class="pill bad">Sem compras registadas: custo a 0</span>`; continue; }
    info.innerHTML = `${eur(f.bob)}/bobine · ${num(f.gUsed, 1)} g com falha = <b>${eur(f.fil, 3)}</b> ${stockPill(shelfG(f.m.code, c.s), f.gUsed, f.m)}`;
  }
  const parts = [];
  c.fils.filter(f => f.m).forEach(f => parts.push([`${dot(f.m)} Filamento ${esc(f.m.code)}`, f.fil]));
  if (!parts.length) parts.push(["Filamento", 0]);
  parts.push([`Eletricidade (${fmtHours(c.hours)})`, c.elec], ["Desgaste da máquina", c.wear]);
  if (c.s.rate || c.labourMin) parts.push([`Mão-de-obra (${num(c.labourMin, 0)} min)`, c.labour]);
  const tot = c.plate || 1;
  $("breakdown").innerHTML = parts.map(([k, v]) => `<div style="padding:.45rem 0; border-bottom:1px solid var(--line)"><div class="row" style="justify-content:space-between"><span>${k}</span><b class="num">${eur(v / u, 3)}</b></div>
      <span class="bar acc" style="margin-top:.35rem"><i style="width:${v / tot * 100}%"></i></span></div>`).join("")
    + `<div class="row" style="justify-content:space-between; padding-top:.6rem"><b>Custo por peça</b><b>${eur(c.piece)}</b></div>`;
  $("kCost").textContent = eur(c.piece);
  $("kCostPlate").textContent = u > 1 ? `${eur(c.plate)} por prato de ${u}` : " ";
  $("kPerHour").textContent = c.hours ? eur(c.plate / c.hours) : "–";
  $("kHours").textContent = c.hours ? `${fmtHours(c.hours)} por prato` : "falta o tempo de impressão";
  let w = "";
  if (c.fils.some(f => f.noPrice)) w += `<div class="notice bad">Há filamentos sem compras: o custo deles está a 0.</div>`;
  if (!c.hours) w += `<div class="notice warn">Falta o tempo de impressão: a luz e o desgaste não estão a contar.</div>`;
  $("calcWarn").innerHTML = w;
  const want = Math.max(1, Math.round(val("oUnits")) || 1), plates = Math.ceil(want / u);
  $("qtyTable").innerHTML = `<table><tbody>
    <tr><td>Pratos a imprimir</td><td class="num">${plates}${plates * u > want ? ` <span class="muted small">(sobram ${plates * u - want})</span>` : ""}</td></tr>
    <tr><td>Tempo de impressora</td><td class="num">${fmtHours(plates * c.hours)}${c.hours ? ` <span class="muted small">≈ ${num(plates * c.hours / 24, 1)} dias</span>` : ""}</td></tr>
    <tr class="total"><td>Custo total</td><td class="num">${eur(plates * c.plate)}</td></tr></tbody></table>`;
  const need = {}; for (const f of c.fils) if (f.m) need[f.m.code] = (need[f.m.code] || 0) + f.gUsed * plates;
  const lines = Object.entries(need).map(([code, g]) => { const st = shelfG(code, c.s), ok = !isFinite(st) || st >= g;
    return `<div class="row small" style="justify-content:space-between; padding:.25rem 0">${dot(matByCode(code))}<span style="flex:1">${esc(code)} · precisa ${num(g, 0)} g</span>${ok ? '<span class="pill ok">Chega</span>' : `<span class="pill bad">Faltam ${num(g - st, 0)} g</span>`}</div>`; }).join("");
  $("qtyStock").innerHTML = lines ? `<div style="margin-top:.8rem">${lines}</div>` : "";
}
function loadProduct(p) {
  $("pName").value = p.name; $("pUnits").value = p.units || 1; $("pHours").value = p.hours ? fmtHours(p.hours) : "";
  $("pLabour").value = p.labour || ""; $("pSize").value = p.size ?? "";
  $("filaments").innerHTML = ""; (p.fils.length ? p.fils : [{}]).forEach(f => addFilRow(f.code || "", f.grams || ""));
  recalc();
}
const currentProduct = () => ({ name: $("pName").value.trim() || "Sem nome", units: Math.max(1, Math.round(val("pUnits")) || 1), hours: parseHours($("pHours").value),
  labour: val("pLabour"), size: $("pSize").value, fils: readFils().filter(f => f.code).map(f => ({ code: f.code, grams: f.grams })) });
const getSaved = () => JSON.parse(localStorage.getItem("prod3d.saved") || "[]");
function renderSaved() {
  const list = getSaved();
  $("savedList").innerHTML = list.length ? `<div style="margin-top:.8rem">` + list.map((p, i) => `
    <div class="list-item"><div class="main"><b>${esc(p.name)}</b><span class="small muted">${eur(p.cost)} por peça · ${new Date(p.at).toLocaleDateString("pt-PT")}</span></div>
    <button class="sm" data-open="${i}">Abrir</button><button class="ghost x" data-del="${i}" title="Apagar">✕</button></div>`).join("") + `</div>` : "";
}
function excelRows(p) {
  const n = v => (Math.round(v * 100) / 100).toString().replace(".", ",");
  return p.fils.map((f, i) => [p.name, f.code, n(f.grams / p.units), i === 0 ? (p.hours ? fmtHours(p.hours / p.units) : "") : "0",
    i === 0 && p.labour ? n(p.labour / p.units) : "", p.units, p.size || ""].join("\t")).join("\n");
}
$("btnAddFil").onclick = () => { addFilRow(); recalc(); };
$("pExisting").onchange = e => { if (e.target.value !== "") { $("pOrder").value = ""; $("pOrderInfo").textContent = ""; loadProduct(groupedProducts()[+e.target.value]); } };
$("pOrder").onchange = e => { if (e.target.value !== "") loadOrderPlate(+e.target.value); else $("pOrderInfo").textContent = ""; };
["pName", "pUnits", "pHours", "pLabour", "pSize", "oUnits"].forEach(id => $(id).addEventListener("input", recalc));
$("btnSaveCalc").onclick = () => { const p = currentProduct(), list = getSaved().filter(x => x.name !== p.name); list.unshift({ ...p, cost: compute().piece, at: Date.now() }); localStorage.setItem("prod3d.saved", JSON.stringify(list)); renderSaved(); toast("Cálculo guardado na app"); };
$("btnCopy").onclick = async () => { const p = currentProduct(); if (!p.fils.length) { toast("Escolha pelo menos um filamento"); return; } try { await navigator.clipboard.writeText(excelRows(p)); toast(`${plural(p.fils.length, "linha copiada", "linhas copiadas")}. Cole na aba Produtos.`); } catch { tell("Não consegui copiar", excelRows(p)); } };
$("savedList").onclick = e => { const o = e.target.dataset.open, d = e.target.dataset.del, list = getSaved(); if (o != null) loadProduct(list[+o]); if (d != null) { list.splice(+d, 1); localStorage.setItem("prod3d.saved", JSON.stringify(list)); renderSaved(); } };

// =====================================================================
// DADOS (editar parâmetros, encomendas e produtos)
// =====================================================================
subTabs("edSeg", "edsub");
function renderData() {
  const s = settings(), P = DATA.params;
  $("paramGrid").innerHTML = PARAMS.filter(def => P[def.key] && P[def.key].row != null && !(s.machineDetail && (def.group === "machine" || def.key === "kwh" || def.key === "machine"))).map(def => {
    const p = P[def.key], v = def.pct ? +(p.value * 100).toFixed(2) : p.value, dis = p.row == null || p.locked;
    return `<label class="f">${def.title} (${def.unit})<input type="number" step="any" data-param="${def.key}" value="${v}" ${dis ? "disabled title='Não encontrado ou é fórmula no Excel'" : ""} class="${p.row && isPending("Parâmetros", "B" + p.row) ? "changed" : ""}"></label>`;
  }).join("");
  if (s.machineDetail) {
    const mk = ["mPrinter", "mResale", "mLife", "mWatts", "kwh", "mOther"].map(k => PARAMS.find(d => d.key === k)).filter(d => P[d.key] && P[d.key].row != null);
    $("wearTable").innerHTML = `<div class="form">${mk.map(def => { const p = P[def.key]; return `<label class="f">${def.title} (${def.unit})<input type="number" step="any" data-param="${def.key}" value="${+(+p.value).toFixed(4)}" ${p.locked ? "disabled title='É uma fórmula no Excel'" : ""} class="${isPending("Parâmetros", "B" + p.row) ? "changed" : ""}"></label>`; }).join("")}</div>`;
  } else if (s.machine) {
    $("wearTable").innerHTML = `<p class="small muted" style="margin-top:0">O vosso Excel usa um valor único para a máquina: <b>Custo da máquina por hora</b>, nos parâmetros ao lado.</p>`;
  } else if (DATA.wear.length) {
    $("wearTable").innerHTML = `<table class="edit"><thead><tr><th>Componente</th><th class="num">Custo (€)</th><th class="num">Duração (h)</th><th class="num">€/hora</th></tr></thead><tbody>` +
      DATA.wear.map(w => `<tr><td>${esc(w.label)}</td>
        <td class="num"><input class="n ${isPending("Parâmetros", "C" + w.row) ? "changed" : ""}" type="number" step="any" data-wear="${w.row}" data-f="cost" value="${+w.cost.toFixed(2)}" ${w.lockC ? "disabled title='Fórmula no Excel'" : ""}></td>
        <td class="num"><input class="n ${isPending("Parâmetros", "D" + w.row) ? "changed" : ""}" type="number" step="any" data-wear="${w.row}" data-f="hours" value="${w.hours}" ${w.lockD ? "disabled title='Fórmula no Excel'" : ""}></td>
        <td class="num" data-wearph="${w.row}">${w.hours > 0 ? eur(w.cost / w.hours, 3) : "–"}</td></tr>`).join("") +
      `<tr class="total"><td>Total</td><td></td><td></td><td class="num" id="wearTotal">${eur(s.wear, 3)}</td></tr></tbody></table>`;
  } else {
    const w = DATA.wearDirect;
    $("wearTable").innerHTML = `<label class="f" style="max-width:14rem">Desgaste por hora (€)<input type="number" step="any" id="edWearDirect" value="${w.value}" ${w.row == null || w.locked ? "disabled" : ""}></label>`;
  }
  updatePerHourSummary(); renderEditOrders(); renderEditProducts(); renderEditPieces();
}
// ===== Peças: pesos de todas as cores, horas e tamanho por linha de encomenda
const PIE_BATCH = new Map();   // linha -> nº de peças a que os valores escritos se referem (só no ecrã; o Excel fica sempre por peça)
function renderPieFil() {
  const s = settings(), codes = [...new Set(DATA.orders.flatMap(o => filsOf(o).map(f => f.code)).filter(Boolean))];
  const rows = codes.map(code => { const m = matByCode(code), shelf = shelfG(code, s), need = reservedG(code, s); return { code, m, shelf, need }; })
    .filter(r => r.need > 0.5).sort((a, b) => (a.shelf - a.need) - (b.shelf - b.need));
  $("edPieFil").innerHTML = rows.length ? `<table style="margin-bottom:1rem"><thead><tr><th>Filamento</th><th class="num">Falta imprimir</th><th class="num">Na prateleira</th><th></th></tr></thead><tbody>${rows.map(r =>
    `<tr><td>${dot(r.m)} <b>${esc(r.code)}</b> <span class="muted small">${esc(matLabel(r.m))}</span></td><td class="num">${num(r.need, 0)} g</td><td class="num">${isFinite(r.shelf) ? num(r.shelf, 0) + " g" : "–"}</td><td class="num">${r.shelf >= r.need ? '<span class="pill ok">Chega</span>' : `<span class="pill bad">Falta ${num(r.need - r.shelf, 0)} g</span>`}</td></tr>`).join("")}</tbody></table>` : "";
}
function renderEditPieces() {
  if (!$("edPieces")) return;
  const q = $("edPieSearch").value.trim().toLowerCase(), all = $("edPieAll").checked, C = DATA.enc, nF = C.fils.length;
  const list = DATA.orders.filter(o => (all || !INACTIVE.has(o.state) || EDIT_KEEP.has(o.row)) && (!q || `${o.id} ${o.client} ${o.product} ${filsOf(o).map(f => f.code).join(" ")}`.toLowerCase().includes(q)));
  const cls = ref => isPending("Encomendas", ref) ? "changed" : "";
  $("edPieces").innerHTML = list.length ? `<table class="edit"><thead><tr><th>Encomenda</th><th>Peça</th><th class="num">Qtd</th><th class="num" title="Nº de peças a que os pesos e as horas escritos se referem">Valores para</th>${C.fils.map((_, i) => `<th class="num">Cor ${i + 1} (g)</th>`).join("")}<th class="num">Horas</th><th class="num">Tamanho (mm)</th><th class="num">Custo/peça</th></tr></thead><tbody>` +
    list.map(o => {
      const b = PIE_BATCH.get(o.row) || 1, fs = filsOf(o), L = o.lock || {}, p = DATA.products.find(x => x.name.toLowerCase() === o.product.toLowerCase()), h = parseHours(o.hoursText);
      return `<tr data-pie="${o.row}"><td><b>${esc(o.id)}</b><span class="sub-line">${esc(o.client)}</span></td><td>${esc(o.product)}<span class="sub-line">${esc(o.state || "Sem estado")}</span></td>
      <td class="num">${o.qty}</td>
      <td class="num"><input class="n" type="number" min="1" step="1" data-pf="batch" value="${b}" style="width:4.5rem"> <span class="muted tiny">peça${b > 1 ? "s" : ""}</span></td>
      ${C.fils.map((_, i) => { const f = fs[i]; if (!f || !f.code) return `<td class="num muted">–</td>`;
        return `<td class="num"><span class="sub-line" style="justify-content:flex-end">${dot(matByCode(f.code))} ${esc(f.code)}</span><input class="n ${cls(C.fils[i].grams + o.row)}" type="number" min="0" step="any" data-pf="g${i}" value="${+(f.grams * b).toFixed(2)}" ${f.lock ? "disabled title='Fórmula no Excel'" : ""}></td>`; }).join("")}
      <td class="num"><input class="h ${cls(C.hours + o.row)}" data-pf="hours" value="${h ? fmtHours(h * b) : ""}" placeholder="2h30" ${L.hours ? "disabled" : ""}></td>
      <td class="num">${p ? `<input class="n ${isPending("Produtos", (DATA.proCols || {}).size + p.row) ? "changed" : ""}" data-pf="size" value="${esc(p.size)}" title="Fica no produto ${esc(p.name)} (aba Produtos)">` : `<span class="muted tiny" title="Não há nenhum produto com este nome na aba Produtos">–</span>`}</td>
      <td class="num" data-pcost>${eur(lineCost(o, settings()).total)}</td></tr>`;
    }).join("") + `</tbody></table>` : `<div class="empty"><b>Nenhuma peça encontrada</b></div>`;
  renderPieFil();
}
$("edPieSearch").addEventListener("input", renderEditPieces);
$("edPieAll").addEventListener("change", renderEditPieces);
$("edPieces").addEventListener("change", e => {
  const t = e.target, f = t.dataset.pf, tr = t.closest("[data-pie]"); if (!f || !tr) return;
  const row = +tr.dataset.pie, o = DATA.orders.find(x => x.row === row); if (!o) return;
  const b = PIE_BATCH.get(row) || 1;
  if (f === "batch") { PIE_BATCH.set(row, Math.max(1, Math.round(toNum(t.value) || 1))); renderEditPieces(); return; }
  if (f === "size") { const p = DATA.products.find(x => x.name.toLowerCase() === o.product.toLowerCase()); if (p) editProductSize(p.row, t.value); renderEditProducts(); renderEditPieces(); return; }
  if (f === "hours") { const h = parseHours(t.value); editOrder(row, "hours", h ? fmtHours(h / b) : ""); }
  if (f[0] === "g") editOrderFilGrams(row, +f.slice(1), (toNum(t.value) || 0) / b);
  EDIT_KEEP.add(row); afterOrderEdit(); renderEditOrders(); renderEditPieces();
  toast(b > 1 ? `${o.id}: guardado por peça (÷ ${b}). Falta guardar no Excel.` : `${o.id}: alterado. Falta guardar no Excel.`, 2500);
});
function updatePerHourSummary() {
  const s = settings();
  const P2 = DATA.params;
  $("perHourSummary").innerHTML = s.machineDetail ? `Cada hora de impressão custa <b>${eur(s.wear, 4)}</b>: depreciação ${eur(P2.mLife.value > 0 ? (P2.mPrinter.value - P2.mResale.value) / P2.mLife.value : 0, 4)} + eletricidade ${eur(s.elecH, 4)}${P2.mOther.value ? " + outros " + eur(P2.mOther.value, 4) : ""}.`
    : s.machine ? `Cada hora de impressão custa <b>${eur(s.wear, 3)}</b>.` : `Cada hora de impressão custa <b>${eur(elecPerHour(s) + s.wear, 3)}</b>: luz ${eur(elecPerHour(s), 4)} + desgaste ${eur(s.wear, 3)}.`;
  const t = $("wearTotal"); if (t) t.textContent = eur(s.wear, 3);
}
function renderEditOrders() {
  const q = $("edOrdSearch").value.trim().toLowerCase(), all = $("edOrdAll").checked, s = settings();
  const list = DATA.orders.filter(o => (all || !INACTIVE.has(o.state) || EDIT_KEEP.has(o.row)) && (!q || `${o.id} ${o.client} ${o.product} ${filsOf(o).map(f => f.code).join(" ")}`.toLowerCase().includes(q)));
  const cls = ref => isPending("Encomendas", ref) ? "changed" : "";
  $("edOrders").innerHTML = list.length ? `<table class="edit"><thead><tr><th>Encomenda</th><th>Produto</th><th class="num">Qtd</th><th class="num">Peso 1.ª cor (g)</th><th class="num">Horas</th><th class="num">Feitas</th><th>Estado</th><th class="num">Custo/peça</th></tr></thead><tbody>` +
    list.map(o => {
      const c = lineCost(o, s), multi = filsOf(o).filter(f => f.code).length > 1, L = o.lock || {};
      return `<tr data-orow="${o.row}"><td><b>${esc(o.id)}</b><span class="sub-line">${esc(o.client)}</span></td><td>${esc(o.product)}<span class="sub-line">${filsLabel(o, multi)}</span>${o.qty > 1 && !L.grams && filsOf(o).some(f => f.grams > 0) ? `<button class="ghost sm" data-split="${o.row}" title="Use se os pesos e as horas que pôs são das ${o.qty} peças juntas">÷ ${o.qty} peças</button>` : ""}</td>
      <td class="num"><input class="n ${cls(encRef("qty", o.row))}" type="number" min="0" step="1" data-o="qty" value="${o.qty}" ${L.qty ? "disabled" : ""}></td>
      <td class="num"><input class="n ${cls(encRef("grams", o.row))}" type="number" min="0" step="any" data-o="grams" value="${o.grams}" ${L.grams ? "disabled" : ""} title="${multi ? "Peso da 1.ª cor" : "Peso por peça"}"></td>
      <td class="num"><input class="h ${cls(encRef("hours", o.row))}" data-o="hours" value="${esc(o.hoursText)}" ${L.hours ? "disabled" : ""}></td>
      <td class="num"><input class="n ${cls(encRef("done", o.row))}" type="number" min="0" max="${o.qty}" step="1" data-o="done" value="${orderDone(o)}" ${FINISHED.has(o.state) || L.done ? "disabled title='Pronta/Entregue contam como feitas'" : ""}></td>
      <td><select data-o="state" class="${cls(encRef("state", o.row))}" ${L.state ? "disabled" : ""}><option value="">—</option>${EXCEL_STATES.map(x => `<option ${x === o.state ? "selected" : ""}>${x}</option>`).join("")}${o.state && !EXCEL_STATES.includes(o.state) ? `<option selected>${esc(o.state)}</option>` : ""}</select></td>
      <td class="num" data-ocost>${eur(c.total)}</td></tr>`;
    }).join("") + `</tbody></table>` : `<div class="empty"><b>Nenhuma linha encontrada</b></div>`;
}
function renderEditProducts() {
  const q = $("edProSearch").value.trim().toLowerCase(), s = settings();
  const list = DATA.products.filter(p => !q || `${p.name} ${p.code}`.toLowerCase().includes(q));
  const cls = ref => isPending("Produtos", ref) ? "changed" : "";
  $("edProducts").innerHTML = list.length ? `<table class="edit"><thead><tr><th>Produto</th><th class="num">Peso (g)</th><th class="num">Horas</th><th class="num">Peças por prato</th><th class="num">Custo/peça</th></tr></thead><tbody>` +
    list.map(p => `<tr data-prow="${p.row}"><td>${esc(p.name)}<span class="sub-line">${dot(matByCode(p.code))} ${esc(p.code)} ${esc(matLabel(matByCode(p.code)))}</span></td>
      <td class="num"><input class="n ${cls("C" + p.row)}" type="number" min="0" step="any" data-p="grams" value="${p.grams}" ${p.lock.C ? "disabled title='Fórmula no Excel'" : ""}></td>
      <td class="num"><input class="h ${cls("D" + p.row)}" data-p="hours" value="${esc(p.hoursText)}" ${p.lock.D ? "disabled" : ""}></td>
      <td class="num"><input class="n ${cls("F" + p.row)}" type="number" min="0" step="1" data-p="qty" value="${p.qty}" ${p.lock.F ? "disabled" : ""}></td>
      <td class="num" data-pcost>${eur(pieceCost(p.code, p.grams, parseHours(p.hoursText), 0, s).total)}</td></tr>`).join("") + `</tbody></table>` : `<div class="empty"><b>Nenhum produto encontrado</b></div>`;
}
$("edOrders").addEventListener("click", async e => {
  const b = e.target.closest("[data-split]"); if (!b) return;
  const row = +b.dataset.split, o = DATA.orders.find(x => x.row === row); if (!o) return;
  const n = o.qty, list = filsOf(o).filter(f => f.code && f.grams > 0).map(f => `${f.code}: ${num(f.grams, 1)} g → ${num(f.grams / n, 2)} g`).join("<br>");
  const h = parseHours(o.hoursText);
  if (!(await modal({ title: `Dividir ${o.id} por ${n} peças?`, html: `<div class="body">Use quando os pesos${h ? " e as horas" : ""} são das ${n} peças juntas. Passam a ser por peça:<br>${esc(list).replace(/&lt;br&gt;/g, "<br>")}${h ? `<br>Horas: ${fmtHours(h)} → ${fmtHours(h / n)}` : ""}</div>`, ok: "Dividir" }))) return;
  splitOrderPerPiece(row, n); EDIT_KEEP.add(row); afterOrderEdit(); renderEditOrders(); toast(`${o.id}: pesos e horas passaram a ser por peça. Falta guardar no Excel.`, 3500);
});
document.querySelector('[data-page="data"]').addEventListener("change", e => {
  const t = e.target, s0 = () => settings();
  if (t.id === "edOrdAll") { renderEditOrders(); return; }
  if (t.id === "edWearDirect") { editWearDirect(t.value); t.classList.add("changed"); updatePerHourSummary(); renderEditOrders(); renderEditProducts(); return; }
  if (t.dataset.param) { editParam(t.dataset.param, t.value); t.classList.toggle("changed", isPending("Parâmetros", "B" + DATA.params[t.dataset.param].row)); updatePerHourSummary(); renderEditOrders(); renderEditProducts(); return; }
  if (t.dataset.wear) {
    const row = +t.dataset.wear; editWear(row, t.dataset.f, t.value);
    t.classList.toggle("changed", isPending("Parâmetros", (t.dataset.f === "cost" ? "C" : "D") + row));
    const w = DATA.wear.find(x => x.row === row); document.querySelector(`[data-wearph="${row}"]`).textContent = w.hours > 0 ? eur(w.cost / w.hours, 3) : "–";
    updatePerHourSummary(); renderEditOrders(); renderEditProducts(); return;
  }
  const tr = t.closest("tr");
  if (t.dataset.o && tr) {
    const row = +tr.dataset.orow; editOrder(row, t.dataset.o, t.value);
    const o = DATA.orders.find(x => x.row === row);
    if (t.dataset.o === "hours") t.value = o.hoursText;
    if (t.dataset.o === "done") { t.value = orderDone(o); const msg = autoState(o.id); if (msg) { toast(msg, 3500); renderEditOrders(); updateCounts(); return; } }
    if (t.dataset.o === "state") EDIT_KEEP.add(row);
    if (t.dataset.o === "state" || t.dataset.o === "qty") { renderEditOrders(); updateCounts(); return; }
    t.classList.toggle("changed", isPending("Encomendas", encRef(t.dataset.o, row)));
    tr.querySelector("[data-ocost]").textContent = eur(lineCost(o, s0()).total);
  }
  if (t.dataset.p && tr) {
    const row = +tr.dataset.prow; editProduct(row, t.dataset.p, t.value);
    const p = DATA.products.find(x => x.row === row), refs = { grams: "C", hours: "D", qty: "F" };
    if (t.dataset.p === "hours") t.value = p.hoursText;
    t.classList.toggle("changed", isPending("Produtos", refs[t.dataset.p] + row));
    tr.querySelector("[data-pcost]").textContent = eur(pieceCost(p.code, p.grams, parseHours(p.hoursText), 0, s0()).total);
  }
});
$("edOrdSearch").addEventListener("input", renderEditOrders);
$("edProSearch").addEventListener("input", renderEditProducts);

// =====================================================================
// DEFINIÇÕES
// =====================================================================
let UPDATE = { state: "idle" };
const segCtl = (key, opts, cur) => `<div class="seg" data-set="${key}">${opts.map(([v, n]) => `<button data-v="${v}" class="${String(cur) === String(v) ? "on" : ""}">${n}</button>`).join("")}</div>`;
function setRow(title, sub, ctl) { return `<div class="set-row"><div class="lbl"><b>${title}</b>${sub ? `<span>${sub}</span>` : ""}</div><div>${ctl}</div></div>`; }
function renderSettings() {
  const isCustom = !ACCENTS.some(a => a.c.toLowerCase() === String(SETTINGS.accent).toLowerCase());
  $("setLook").innerHTML =
    setRow("Tema", "Automático segue o Windows/macOS.", segCtl("theme", [["light", "Claro"], ["dark", "Escuro"], ["auto", "Automático"]], SETTINGS.theme)) +
    setRow("Cor de destaque", "Botões, menu e números principais.", `<div class="swatches">${ACCENTS.map(a => `<button class="swatch ${a.c.toLowerCase() === String(SETTINGS.accent).toLowerCase() ? "on" : ""}" data-accent="${a.c}" title="${a.name}" style="background:${a.c}"></button>`).join("")}
      <label class="swatch-custom ${isCustom ? "on" : ""}" title="Escolher outra cor"><input type="color" id="setAccentCustom" value="${SETTINGS.accent}"></label></div>`) +
    setRow("Tamanho da letra", "Aumenta ou diminui tudo na app.", segCtl("fontSize", FONT_SIZES.map(f => [f.v, f.n]), SETTINGS.fontSize)) +
    setRow("Espaçamento", "Compacto mostra mais informação no ecrã.", segCtl("density", [["comfortable", "Confortável"], ["compact", "Compacto"]], SETTINGS.density)) +
    setRow("Ao abrir a app", "", segCtl("startPage", [["home", "Início"], ["orders", "Encomendas"], ["last", "Onde fiquei"]], SETTINGS.startPage)) +
    `<div style="padding-top:.9rem"><button class="sm" id="setReset">Repor o aspeto original</button></div>`;
  $("setCalc").innerHTML =
    setRow("Como a app calcula", "Exatamente como o Excel: preço médio das compras (aba Materiais), custo da máquina e eletricidade da aba Parâmetros, stock e lucros como nas abas Materiais e Resumo.", "") +
    setRow("Parâmetros de custo", "Taxa de falha, mão-de-obra, consumo, preço da eletricidade e desgaste da máquina.", `<button class="sm" data-go="data">Abrir em Dados</button>`);
  $("setFile").innerHTML =
    setRow("Excel em uso", esc(FILE_PATH || "nenhum"), `<div class="row"><button class="sm" id="setOpen">Abrir outro…</button>${FILE_PATH && bridge ? `<button class="sm" id="setReveal">Mostrar na pasta</button>` : ""}</div>`) +
    setRow("Abrir sozinho", "Ao arrancar, lê logo o último Excel.", segCtl("autoOpen", [[true, "Sim"], [false, "Não"]], SETTINGS.autoOpen)) +
    setRow("Cópias de segurança", "Antes de cada gravação a app guarda uma cópia do Excel (as últimas 30).", bridge ? `<button class="sm" id="setBackups">Abrir a pasta</button>` : "");
  renderUpdateBox();
  // pré-visualização com o aspeto atual
  $("setPreview").innerHTML = `<div class="preview-card stack" style="gap:.8rem">
    <div class="kpis"><div class="kpi main"><div class="k">Por receber</div><div class="v">${eur(128.5)}</div><div class="s">3 encomendas</div></div><div class="kpi"><div class="k">Lucro este mês</div><div class="v">${eur(86.2)}</div><div class="s">12,00 € a mais que no mês passado</div></div></div>
    <div class="row"><span class="pill acc">Em produção</span><span class="pill warn">Confirmada</span><span class="pill ok">Entregue</span><span class="spacer"></span><button class="sm">Botão</button><button class="sm primary">Guardar</button></div>
    <div class="chart" id="setChart"></div></div>`;
  barChart($("setChart"), null, [{ label: "set", a: 120, b: 40 }, { label: "out", a: 180, b: 75 }, { label: "nov", a: 240, b: 110 }, { label: "dez", a: 160, b: 62 }], undefined, 150);
}
function renderUpdateBox() {
  const u = UPDATE, msg = {
    idle: "Procura sozinha ao abrir a app e de 3 em 3 horas.", checking: "A procurar…", none: "Tem a versão mais recente.", dev: "As atualizações só funcionam na app instalada.",
    available: `Há uma versão nova (${u.version}).`, downloading: `A descarregar a versão nova… ${u.percent || 0}%`,
    ready: `A versão ${u.version} está pronta. Instala-se quando fechar a app, ou agora.`, error: `Não consegui verificar: ${u.message || "erro"}`,
  }[u.state] || "";
  const btn = u.state === "ready" ? `<button class="primary sm" id="setInstall">Reiniciar e atualizar</button>`
    : u.state === "available" ? `<button class="primary sm" id="setDownload">Atualizar</button>`
    : `<button class="sm" id="setCheck" ${u.state === "checking" || u.state === "downloading" ? "disabled" : ""}>Procurar atualizações</button>`;
  $("setUpdate").innerHTML = setRow(`Versão ${esc(APP_INFO.version || "—")}`, esc(msg), btn);
}
// ---- aviso de versão nova: pergunta se quer atualizar
let UPD_ACCEPTED = false, UPD_ASKED = "";
async function startUpdate() {
  UPD_ACCEPTED = true; UPDATE = { ...UPDATE, state: "downloading", percent: 0 }; if (CURRENT === "settings" && DATA) renderUpdateBox();
  toast("A descarregar a versão nova…", 3000); bridge.downloadUpdate();
}
async function installNow() {
  if (PENDING.size && !(await ask("Alterações por guardar", `Tem ${plural(PENDING.size, "alteração", "alterações")} por guardar. Ficam guardadas na app e voltam a aparecer depois da atualização.`, "Atualizar"))) return;
  bridge.installUpdate();
}
async function onUpdateStatus(u) {
  UPDATE = u; if (CURRENT === "settings" && DATA) renderUpdateBox();
  if (u.state === "available" && !UPD_ACCEPTED && UPD_ASKED !== u.version) {
    UPD_ASKED = u.version;   // pergunta uma vez por versão enquanto a app estiver aberta
    if (await modal({ title: "Há uma versão nova", body: `Encontrei a versão ${u.version} do Nook Gestão (tem a ${APP_INFO.version || "—"}). Quer atualizar agora?\n\nSe escolher "Mais tarde", pode atualizar em Definições.`, ok: "Atualizar", cancel: "Mais tarde" })) startUpdate();
    else toast("Pode atualizar mais tarde em Definições", 3500);
  }
  if (u.state === "ready" && UPD_ACCEPTED) {
    UPD_ACCEPTED = false;
    if (await modal({ title: "Atualização pronta", body: `A versão ${u.version} já foi descarregada. A app fecha e volta a abrir já atualizada.`, ok: "Reiniciar agora", cancel: "Ao fechar a app" })) installNow();
    else toast(`A versão ${u.version} instala-se quando fechar a app`, 4000);
  }
}
document.querySelector('[data-page="settings"]').addEventListener("click", async e => {
  const b = e.target.closest("button"); if (!b) return;
  const seg = b.closest("[data-set]");
  if (seg) { let v = b.dataset.v; const key = seg.dataset.set; if (key === "fontSize") v = +v; if (key === "autoOpen") v = v === "true"; saveSettings({ [key]: v }); renderSettings(); return; }
  if (b.dataset.accent) { saveSettings({ accent: b.dataset.accent }); renderSettings(); return; }
  if (b.id === "setReset") { saveSettings({ theme: DEFAULT_SETTINGS.theme, accent: DEFAULT_SETTINGS.accent, fontSize: DEFAULT_SETTINGS.fontSize, density: DEFAULT_SETTINGS.density }); renderSettings(); toast("Aspeto original reposto"); }
  if (b.id === "setOpen") pickAndOpen();
  if (b.id === "setReveal") bridge.reveal(FILE_PATH);
  if (b.id === "setBackups") bridge.openBackups();
  if (b.id === "setCheck") { if (!bridge) return; UPDATE = { state: "checking" }; renderUpdateBox(); bridge.checkUpdates(); }
  if (b.id === "setDownload") startUpdate();
  if (b.id === "setInstall") installNow();
});
document.querySelector('[data-page="settings"]').addEventListener("input", e => { if (e.target.id === "setAccentCustom") { saveSettings({ accent: e.target.value }); document.querySelectorAll(".swatch").forEach(s => s.classList.remove("on")); e.target.parentElement.classList.add("on"); } });
document.querySelector('[data-page="settings"]').addEventListener("change", e => {

  if (e.target.id === "setAccentCustom") renderSettings();
});

// =====================================================================
// abrir, guardar, descartar
// =====================================================================
function updateFileInfo() {
  if (!DATA) return;
  $("fileName").textContent = DATA.fileName;
  const d = new Date(DATA.loadedAt);
  $("fileWhen").textContent = `lido às ${d.toLocaleTimeString("pt-PT", { hour: "2-digit", minute: "2-digit" })}${d.toDateString() !== new Date().toDateString() ? " de " + d.toLocaleDateString("pt-PT") : ""}`;
}
function showApp() { $("welcome").classList.add("hidden"); $("shell").classList.remove("hidden"); }
function showWelcome(msg) {
  $("shell").classList.add("hidden"); $("welcome").classList.remove("hidden");
  $("welcomeLast").textContent = msg || (FILE_PATH ? `Último ficheiro: ${FILE_PATH}` : "");
}
async function loadBuffer(buf, name, path) {
  try {
    DATA = await parseWorkbook(buf, name);
    PENDING.clear(); FILE_PATH = path || ""; localStorage.setItem("nook.path", FILE_PATH);
    savePending(); showApp(); $("restoreBanner").classList.add("hidden");
    renderAll();
    return true;
  } catch (e) { console.error(e); await tell("Não consegui ler o ficheiro", e.message); return false; }
}
async function loadFromPath(p, quiet) {
  const r = await bridge.readFile(p);
  if (!r || r.error) { if (quiet) showWelcome(`Não encontrei o último Excel (${p}). ${r ? r.error : ""}`); else tell("Não consegui abrir o ficheiro", r ? r.error : ""); return false; }
  const ok = await loadBuffer(r.data, r.name, r.path);
  if (ok && !quiet) toast(`Lidas ${plural(DATA.orders.length, "linha", "linhas")} de encomendas e ${plural(DATA.materials.length, "filamento", "filamentos")}`);
  return ok;
}
async function pickAndOpen() {
  if (PENDING.size && !(await ask("Alterações por guardar", `Tem ${plural(PENDING.size, "alteração", "alterações")} por guardar. Abrir o Excel de novo descarta-as.`, "Descartar e abrir", true))) return;
  const f = await bridge.pickFile(); if (!f) return;
  if (await loadBuffer(f.data, f.name, f.path)) toast(`Aberto: ${f.name}`);
}
async function reload() {
  if (!FILE_PATH) return pickAndOpen();
  if (PENDING.size && !(await ask("Alterações por guardar", `Tem ${plural(PENDING.size, "alteração", "alterações")} por guardar. Ler o Excel de novo descarta-as.`, "Descartar e ler", true))) return;
  if (await loadFromPath(FILE_PATH, false)) {}
}
async function saveToExcel() {
  if (!PENDING.size) return;
  if (!FILE_PATH) { tell("Sem ficheiro", "Abra o Excel primeiro."); return; }
  const btn = $("btnSave"); btn.disabled = true; btn.textContent = "A guardar…";
  try {
    const changes = [...PENDING.values()];
    const r = await bridge.readFile(FILE_PATH); if (r.error) throw new Error(r.error);
    const wb = await openWorkbook(r.data), problems = [], blocked = [];
    for (const ch of [...changes]) {
      const sh = await wb.sheet(ch.sheet); if (!sh) { problems.push(`Aba ${ch.sheet} não existe`); continue; }
      if (sh.isProtected(ch.ref) || ch.opts) { blocked.push(ch); changes.splice(changes.indexOf(ch), 1); continue; }
      if (sh.isFormula(ch.ref) && !(ch.opts && ch.opts.replaceFormula)) problems.push(`${ch.sheet}!${ch.ref} é uma fórmula`);
      for (const ck of ch.checks || []) {
        if (ck.isFormula != null) { if (sh.isFormula(ck.ref) !== ck.isFormula) problems.push(`${ch.sheet}!${ck.ref}: ${ck.isFormula ? "esperava uma fórmula" : "não esperava uma fórmula"}`); continue; }
        if (!same(sh.get(ck.ref) ?? "", ck.expect ?? "")) problems.push(`${ch.sheet}!${ck.ref}: esperava "${ck.expect}", está "${sh.get(ck.ref) ?? ""}"`);
      }
    }
    if (problems.length) {
      await tell("O Excel mudou desde que foi lido", "Não escrevi nada, para não estragar dados:\n\n• " + [...new Set(problems)].slice(0, 8).join("\n• ") + "\n\nCarregue em \"Ler o Excel de novo\" e refaça as alterações.");
      return;
    }
    if (!changes.length) { await tell("Nada para escrever", "Todas as alterações eram em células pretas (calculadas), que a app não escreve."); PENDING.clear(); savePending(); renderAll(); return; }
    const out = await writeChanges(r.data, changes);
    await bridge.backup(r.name, r.data);
    const w = await bridge.writeFile(FILE_PATH, out); if (w.error) throw new Error(w.error);
    const n = changes.length;
    PENDING.clear();
    DATA = await parseWorkbook(out, r.name); savePending(); renderAll();
    toast(`${plural(n, "alteração guardada", "alterações guardadas")} no Excel`, 4000);
    if (blocked.length) tell("Algumas células não foram escritas", `${plural(blocked.length, "alteração era", "alterações eram")} em células pretas (calculadas) e ficaram como estavam no Excel:\n\n• ` + [...new Set(blocked.map(b => `${b.sheet}!${b.ref}`))].slice(0, 10).join("\n• "));
  } catch (e) { console.error(e); tell("Não consegui guardar", e.message); }
  finally { btn.disabled = false; btn.textContent = "Guardar no Excel"; }
}
async function discardChanges() {
  if (!PENDING.size || !(await ask("Descartar alterações?", `As ${plural(PENDING.size, "alteração", "alterações")} por guardar perdem-se.`, "Descartar", true))) return;
  for (const ch of PENDING.values()) applyOrigLocally(ch);
  DATA.orders = DATA.orders.filter(o => !o.isNew); DATA.clients = (DATA.clients || []).filter(c => !c.isNew);
  DATA.purchases = DATA.purchases.filter(p => !p.isNew); DATA.materials = DATA.materials.filter(m => !m.isNew);
  PENDING.clear(); savePending(); renderAll(); toast("Alterações descartadas");
}
function applyOrigLocally(ch) {
  const row = splitRef(ch.ref)[1], col = splitRef(ch.ref)[0], v = ch.orig;
  if (ch.sheet === "Encomendas") { const o = DATA.orders.find(x => x.row === row); if (!o) return;
    const C = DATA.enc;
    if (col === C.qty) o.qty = toNum(v) || 0; if (col === C.fils[0].grams) { o.grams = toNum(v) || 0; if (o.fils && o.fils[0]) o.fils[0].grams = o.grams; } if (col === C.hours) o.hoursText = v ?? "";
    if (col === C.state) o.state = v || ""; if (col === (C.done || C.doneNew)) o.doneX = toNum(v) || 0; if (col === C.paid) o.paid = v || ""; if (col === C.recv) o.recv = v || ""; }
  if (ch.sheet === "Produtos") { const p = DATA.products.find(x => x.row === row); if (!p) return;
    if (col === "C") p.grams = toNum(v) || 0; if (col === "D") p.hoursText = v ?? ""; if (col === "F") p.qty = toNum(v) || 0; }
  if (ch.sheet === "Parâmetros") {
    for (const k in DATA.params) if (DATA.params[k].row === row && col === "B") DATA.params[k].value = toNum(v) || 0;
    if (DATA.wearDirect.row === row && col === "B") DATA.wearDirect.value = toNum(v) || 0;
    const w = DATA.wear.find(x => x.row === row); if (w) { if (col === "C") w.cost = toNum(v) || 0; if (col === "D") w.hours = toNum(v) || 0; }
  }
}
$("btnSave").onclick = saveToExcel;
$("btnDiscard").onclick = discardChanges;
$("btnReload").onclick = reload;
$("btnWelcomeOpen").onclick = pickAndOpen;
document.addEventListener("keydown", e => { if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") { e.preventDefault(); saveToExcel(); } });

// arrastar o Excel para a janela
document.addEventListener("dragover", e => { e.preventDefault(); document.body.classList.add("dragging"); });
document.addEventListener("dragleave", e => { if (!e.relatedTarget) document.body.classList.remove("dragging"); });
document.addEventListener("drop", async e => {
  e.preventDefault(); document.body.classList.remove("dragging");
  const f = e.dataTransfer.files[0]; if (!f || !/\.xls[xm]$/i.test(f.name)) { toast("Arraste um ficheiro .xlsx"); return; }
  if (PENDING.size && !(await ask("Alterações por guardar", "Abrir outro Excel descarta as alterações por guardar.", "Descartar e abrir", true))) return;
  const p = bridge ? bridge.pathForFile(f) : "";
  if (p) await loadFromPath(p, false); else await loadBuffer(await f.arrayBuffer(), f.name, "");
});

// =====================================================================
// arranque
// =====================================================================
async function start() {
  applySettings(); buildMenu();
  if (!bridge) { showWelcome("Esta página precisa de ser aberta pela app Nook Gestão."); return; }
  APP_INFO = await bridge.info();
  bridge.onUpdate(onUpdateStatus);
  bridge.onFileChanged(async () => {
    if (!DATA) return;
    if (!PENDING.size) { if (await loadFromPath(FILE_PATH, true)) toast("O Excel foi alterado fora da app: dados atualizados"); return; }
    const b = $("restoreBanner"); b.classList.remove("hidden");
    b.innerHTML = `<span class="alert-ico warn">${ICON.alert}</span><span style="flex:1">O Excel foi alterado fora da app. Ao guardar, a app confirma que as suas alterações ainda batem certo.</span><button class="sm" id="bnHide">OK</button>`;
    $("bnHide").onclick = () => b.classList.add("hidden");
  });
  const page = SETTINGS.startPage === "last" ? localStorage.getItem("nook.page") || "home" : SETTINGS.startPage;
  let cached = null; try { cached = PENDING.size ? JSON.parse(localStorage.getItem("prod3d.data") || "null") : null; } catch {}
  if (cached && cached.orders && cached.stockInfo && cached.money && cached.enc) {
    DATA = cached; showApp(); showPage(page); updateFileInfo(); updatePendingBar(); updateCounts();
    const b = $("restoreBanner"); b.classList.remove("hidden");
    b.innerHTML = `<span class="alert-ico info">${ICON.info}</span><span style="flex:1">Ficaram <b>${plural(PENDING.size, "alteração", "alterações")}</b> por guardar da última vez.</span><button class="sm" id="bnView">Ver</button><button class="sm primary" id="bnSave">Guardar no Excel</button>`;
    $("bnView").onclick = () => $("btnPendingView").click(); $("bnSave").onclick = async () => { await saveToExcel(); if (!PENDING.size) b.classList.add("hidden"); };
    return;
  }
  PENDING.clear();
  if (FILE_PATH && SETTINGS.autoOpen && await loadFromPath(FILE_PATH, true)) { showPage(page); return; }
  if (!DATA) showWelcome();
}
start();
