"use strict";
// Núcleo: leitura do Excel, alterações pendentes e cálculos (sem interface)
// =====================================================================
// utilidades
// =====================================================================
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"]/g, ch => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[ch]));
const eur = (v, d = 2) => (isFinite(v) ? v : 0).toLocaleString("pt-PT", { style: "currency", currency: "EUR", minimumFractionDigits: d, maximumFractionDigits: d });
const num = (v, d = 1) => (isFinite(v) ? v : 0).toLocaleString("pt-PT", { minimumFractionDigits: d, maximumFractionDigits: d });
const toNum = v => { if (typeof v === "number") return v; if (v == null || v === "") return NaN; return parseFloat(String(v).replace(/[^\d,.\-]/g, "").replace(",", ".")); };
function parseHours(v) {
  if (v == null || v === "") return 0;
  if (typeof v === "number") return v;
  const s = String(v).trim().toLowerCase().replace(/\s/g, "");
  const m = s.match(/^(\d+)h(\d{0,2})/); if (m) return +m[1] + (m[2] ? +m[2] / 60 : 0);
  const mm = s.match(/^(\d+):(\d{1,2})$/); if (mm) return +mm[1] + +mm[2] / 60;
  const n = toNum(s); return isFinite(n) ? n : 0;
}
const fmtHours = h => { const t = Math.round(h * 60); return Math.floor(t / 60) + "h" + String(t % 60).padStart(2, "0"); };
const fmtDate = n => typeof n === "number" ? new Date(Math.round((n - 25569) * 86400000)).toLocaleDateString("pt-PT") : "";
const val = id => { const n = toNum($(id).value); return isFinite(n) ? n : 0; };
const same = (a, b) => (typeof a === "number" || typeof b === "number") ? Math.abs((toNum(a) || 0) - (toNum(b) || 0)) < 1e-9 : String(a ?? "").trim() === String(b ?? "").trim();
function toast(msg, ms = 2600) { const t = $("toast"); t.textContent = msg; t.classList.add("show"); clearTimeout(t._h); t._h = setTimeout(() => t.classList.remove("show"), ms); }
const sum = (ls, f) => ls.reduce((a, l) => a + f(l), 0);

// =====================================================================
// leitura dos dados do Excel
// =====================================================================
let DATA = null;
let FILE_PATH = localStorage.getItem("nook.path") || "";
let PENDING = new Map(JSON.parse(localStorage.getItem("prod3d.pending") || "[]"));
const STATES = ["Sem estado", "Orçamento", "Confirmada", "Em produção", "Pronta", "Entregue", "Cancelada"];
const EXCEL_STATES = STATES.slice(1);
const DEDUCTED = new Set(["Em produção", "Pronta", "Entregue"]);   // o Excel desconta o filamento destas
const FINISHED = new Set(["Pronta", "Entregue"]);                  // contam sempre como feitas
const PARAMS = [
  { key: "fail", label: "taxa de falha", title: "Taxa de falha", unit: "%", pct: true, def: 0.05 },
  { key: "rate", label: "valor da hora de trabalho", title: "Valor da hora de trabalho", unit: "€/h", def: 0 },
  { key: "watts", label: "potência média", title: "Potência da impressora", unit: "W", def: 120 },
  { key: "kwh", label: "preço da eletricidade", title: "Eletricidade sem IVA", unit: "€/kWh", def: 0.1711 },
  { key: "vat", label: "iva da eletricidade", title: "IVA da eletricidade", unit: "%", pct: true, def: 0.23 },
];
let shownStates = new Set(JSON.parse(localStorage.getItem("prod3d.states") || "null") || ["Sem estado", "Confirmada", "Em produção"]);

async function parseWorkbook(buf, fileName) {
  const wb = await openWorkbook(buf);
  const sMat = await wb.sheet("materiais"), sCom = await wb.sheet("compras"), sPar = await wb.sheet("parâmetros");
  const sPro = await wb.sheet("produtos"), sEnc = await wb.sheet("encomendas"), sTes = await wb.sheet("testes e ofertas");
  if (!sMat || !sCom || !sEnc) throw new Error("Não encontrei as abas Materiais, Compras e Encomendas neste ficheiro.");
  const g = (s, r) => s ? s.get(r) : undefined;
  const materials = [];
  for (let r = 2; r <= 1000; r++) {
    const code = g(sMat, "A" + r); if (code == null) continue;
    materials.push({ row: r, code: String(code).trim(), type: g(sMat, "B" + r) || "", brand: g(sMat, "C" + r) || "", color: g(sMat, "D" + r) || "",
      kg: toNum(g(sMat, "E" + r)) || 1, minStock: toNum(g(sMat, "J" + r)), supplier: String(g(sMat, "F" + r) || "").trim() });
  }
  const matLastRow = Math.max(1, ...materials.map(m => m.row));
  let matFormulaRows = matLastRow; while (sMat.isFormula("I" + (matFormulaRows + 1))) matFormulaRows++;
  const purchases = [];
  for (let r = 2; r <= 3000; r++) {
    const code = g(sCom, "B" + r); if (code == null) continue;
    const qty = toNum(g(sCom, "E" + r)) || 0, price = toNum(g(sCom, "F" + r)), tot = toNum(g(sCom, "G" + r));
    purchases.push({ row: r, code: String(code).trim(), date: typeof g(sCom, "A" + r) === "number" ? g(sCom, "A" + r) : 0, qty, price,
      total: isFinite(tot) ? tot : qty * (price || 0), payer: String(g(sCom, "I" + r) || "").trim(), name: String(g(sCom, "C" + r) || "").trim(),
      supplier: String(g(sCom, "D" + r) || "").trim(), notes: String(g(sCom, "H" + r) || "").trim() });
  }
  // linha do total por baixo das compras (B vazio e G com fórmula)
  const comLastRow = Math.max(1, ...purchases.map(p => p.row));
  let comTotalRow = null; for (let r = comLastRow + 1; r <= comLastRow + 5; r++) if (sCom.get("B" + r) == null && sCom.isFormula("G" + r)) { comTotalRow = r; break; }
  const comFormulas = { C: sCom.isFormula("C" + comLastRow), G: sCom.isFormula("G" + comLastRow) };
  const tests = [];
  if (sTes) for (let r = 2; r <= 3000; r++) { const code = g(sTes, "D" + r), gr = toNum(g(sTes, "E" + r)); if (code != null && isFinite(gr)) tests.push({ code: String(code).trim(), grams: gr, date: g(sTes, "A" + r), hoursText: g(sTes, "F" + r) ?? "", type: g(sTes, "B" + r) || "", desc: g(sTes, "C" + r) || "" }); }

  // dinheiro: investimento, sócios, custos fixos (aba Parâmetros) e outras despesas (aba Sócios)
  const money = { start: null, year: new Date().getFullYear(), vatLimit: 15000, vatTol: 18750, fixedMonthly: 0, invest: [], partners: [], expenses: [] };
  if (sPar) {
    let sec = "";
    for (let r = 1; r <= 300; r++) {
      const a = String(g(sPar, "A" + r) ?? "").trim(), low = a.toLowerCase(), b = g(sPar, "B" + r);
      if (low.startsWith("início da atividade")) money.start = typeof b === "number" ? b : null;
      else if (low.startsWith("ano em análise")) money.year = toNum(b) || money.year;
      else if (low.startsWith("limite de isenção")) money.vatLimit = toNum(b) || money.vatLimit;
      else if (low.startsWith("limite de tolerância")) money.vatTol = toNum(b) || money.vatTol;
      else if (low.startsWith("total mensal")) money.fixedMonthly = toNum(b) || 0;
      if (low === "equipamento" && String(b ?? "").toLowerCase().startsWith("data")) { sec = "inv"; continue; }
      if (low === "sócios" && String(b ?? "").toLowerCase().startsWith("%")) { sec = "soc"; continue; }
      if (sec === "inv") { if (low.startsWith("total")) { sec = ""; continue; } const v = toNum(g(sPar, "C" + r)); if (a && isFinite(v)) money.invest.push({ row: r, label: a, date: b, value: v, payer: String(g(sPar, "E" + r) || "").trim() }); }
      if (sec === "soc") { if (!a || low.startsWith("total")) { sec = ""; continue; } money.partners.push({ name: a, pct: toNum(b) || 0 }); }
    }
  }
  const sSoc = await wb.sheet("sócios");
  if (sSoc) {
    let on = false;
    for (let r = 1; r <= 400; r++) {
      const a = String(g(sSoc, "A" + r) ?? "").trim().toLowerCase(), b = String(g(sSoc, "B" + r) ?? "").trim().toLowerCase();
      if (!on) { if (a === "data" && b.startsWith("descri")) on = true; continue; }
      const v = g(sSoc, "C" + r); if (v == null || v === "") continue;
      money.expenses.push({ row: r, date: g(sSoc, "A" + r), desc: g(sSoc, "B" + r) || "", value: toNum(v), isText: typeof v !== "number", payer: String(g(sSoc, "D" + r) || "").trim() });
    }
  }

  // parâmetros: encontrados pelo texto da coluna A
  const params = {}, wear = [];
  for (const p of PARAMS) params[p.key] = { value: p.def, row: null, locked: true };
  let wearDirect = { value: 0, row: null, locked: true };
  if (sPar) {
    let inWear = false;
    for (let r = 1; r <= 300; r++) {
      const label = String(g(sPar, "A" + r) || "").trim(), low = label.toLowerCase();
      if (low.startsWith("peça / componente")) { inWear = true; continue; }
      if (inWear) {
        if (!label || low.startsWith("total desgaste")) { inWear = false; continue; }
        wear.push({ row: r, label, cost: toNum(g(sPar, "C" + r)) || 0, hours: toNum(g(sPar, "D" + r)) || 0, lockC: sPar.isFormula("C" + r), lockD: sPar.isFormula("D" + r) });
        continue;
      }
      for (const p of PARAMS) if (low.startsWith(p.label) && params[p.key].row == null) params[p.key] = { value: toNum(g(sPar, "B" + r)) || 0, row: r, label, locked: sPar.isFormula("B" + r) };
      if (low.startsWith("desgaste") && wearDirect.row == null) wearDirect = { value: toNum(g(sPar, "B" + r)) || 0, row: r, label, locked: sPar.isFormula("B" + r) };
    }
  }
  const products = [];
  if (sPro) for (let r = 2; r <= 1000; r++) {
    const name = g(sPro, "A" + r); if (name == null) continue;
    products.push({ row: r, name: String(name).trim(), code: String(g(sPro, "B" + r) || "").trim(), grams: toNum(g(sPro, "C" + r)) || 0,
      hoursText: g(sPro, "D" + r) ?? "", qty: toNum(g(sPro, "F" + r)) || 0, size: g(sPro, "G" + r) ?? "",
      lock: { C: sPro.isFormula("C" + r), D: sPro.isFormula("D" + r), F: sPro.isFormula("F" + r) } });
  }
  const orders = [];
  for (let r = 2; r <= 5000; r++) {
    if (g(sEnc, "A" + r) == null && g(sEnc, "B" + r) == null) continue;
    orders.push({ row: r, date: g(sEnc, "A" + r), id: String(g(sEnc, "B" + r) ?? "").trim() || "(sem nº)", client: g(sEnc, "C" + r) || "", product: g(sEnc, "D" + r) || "",
      code: String(g(sEnc, "E" + r) || "").trim(), qty: toNum(g(sEnc, "F" + r)) || 0, grams: toNum(g(sEnc, "G" + r)) || 0, hoursText: g(sEnc, "H" + r) ?? "",
      labour: toNum(g(sEnc, "I" + r)) || 0, state: String(g(sEnc, "T" + r) || "").trim(), notes: g(sEnc, "V" + r) || "", doneX: toNum(g(sEnc, "Z" + r)) || 0,
      pack: toNum(g(sEnc, "J" + r)) || 0, price: toNum(g(sEnc, "K" + r)) || 0, paid: String(g(sEnc, "U" + r) || "").trim(), recv: String(g(sEnc, "Y" + r) || "").trim(),
      lock: { F: sEnc.isFormula("F" + r), G: sEnc.isFormula("G" + r), H: sEnc.isFormula("H" + r), T: sEnc.isFormula("T" + r), Z: sEnc.isFormula("Z" + r), U: sEnc.isFormula("U" + r), Y: sEnc.isFormula("Y" + r) } });
  }
  const hasDoneCol = String(g(sEnc, "Z1") || "").toLowerCase().includes("feit");
  // clientes e catálogo (preços praticados)
  const clients = [], sCli = await wb.sheet("clientes");
  // lista contínua a partir da linha 2 (abaixo da lista há uma nota de instruções)
  let clientRows = 1;
  if (sCli) for (let r = 2; r <= 1000; r++) { const n = g(sCli, "A" + r); if (n == null || !String(n).trim()) break; clients.push({ row: r, name: String(n).trim(), contact: String(g(sCli, "C" + r) ?? "") }); clientRows = r; }
  const catalog = [];
  for (const name of Object.keys(wb.paths).filter(n => n.startsWith("catálogo") || n.startsWith("catalogo"))) {
    const sc = await wb.sheet(name);
    for (let r = 2; r <= 1000; r++) { const n = g(sc, "A" + r), p = toNum(g(sc, "C" + r)); if (n != null && String(n).trim() && isFinite(p)) catalog.push({ name: String(n).trim(), price: p }); }
  }
  const lastOrderRow = Math.max(1, ...Object.keys(sEnc.cells).filter(k => /^[A-K]\d+$/.test(k)).map(k => splitRef(k)[1]));
  return { materials, purchases, tests, params, wear, wearDirect, products, orders, hasDoneCol, money, clients, clientRows, catalog, lastOrderRow,
    stockInfo: { matLastRow, matFormulaRows, comLastRow, comTotalRow, comFormulas }, fileName, loadedAt: Date.now() };
}

// =====================================================================
// alterações pendentes
// =====================================================================
function savePending() { localStorage.setItem("prod3d.pending", JSON.stringify([...PENDING])); localStorage.setItem("prod3d.data", JSON.stringify(DATA)); updatePendingBar(); }
// regista uma escrita; "orig" é o valor lido do Excel (se voltar ao original, deixa de estar pendente)
function stage(sheet, ref, value, orig, checks, desc, styleFrom, opts, tag) {
  const key = `${sheet}!${ref}`;
  if (!opts && same(value ?? "", orig ?? "")) PENDING.delete(key);
  else PENDING.set(key, { sheet, ref, value, orig, checks, desc, styleFrom, opts, tag });
  savePending();
}
const isPending = (sheet, ref) => PENDING.has(`${sheet}!${ref}`);
const origOf = (sheet, ref, current) => PENDING.has(`${sheet}!${ref}`) ? PENDING.get(`${sheet}!${ref}`).orig : current;

function editOrder(row, field, raw) {
  const o = DATA.orders.find(x => x.row === row); if (!o) return;
  const checks = [{ ref: "B" + row, expect: o.id === "(sem nº)" ? "" : o.id }, { ref: "D" + row, expect: o.product }];
  const what = `${o.id} · ${o.product}`;
  if (field === "qty") { const v = Math.max(0, Math.round(toNum(raw) || 0)); stage("Encomendas", "F" + row, v, origOf("Encomendas", "F" + row, o.qty), checks, `${what}: quantidade`); o.qty = v; if (o.doneX > v) editOrder(row, "done", v); }
  if (field === "grams") { const v = Math.max(0, toNum(raw) || 0); stage("Encomendas", "G" + row, v, origOf("Encomendas", "G" + row, o.grams), checks, `${what}: peso`); o.grams = v; }
  if (field === "hours") { const h = parseHours(raw), v = h ? fmtHours(h) : "0"; stage("Encomendas", "H" + row, v, origOf("Encomendas", "H" + row, o.hoursText), checks, `${what}: horas`); o.hoursText = v; }
  if (field === "paid") { const v = raw || ""; stage("Encomendas", "U" + row, v || null, origOf("Encomendas", "U" + row, o.paid || null), checks, `${what}: pago?`, "U2"); o.paid = v; }
  if (field === "recv") { const v = raw || ""; stage("Encomendas", "Y" + row, v || null, origOf("Encomendas", "Y" + row, o.recv || null), checks, `${what}: recebido por`, "Y2"); o.recv = v; }
  if (field === "state") { const v = raw || ""; stage("Encomendas", "T" + row, v || null, origOf("Encomendas", "T" + row, o.state), checks, `${what}: estado`); o.state = v; }
  if (field === "done") {
    const v = Math.min(o.qty, Math.max(0, Math.round(toNum(raw) || 0)));
    stage("Encomendas", "Z" + row, v || null, origOf("Encomendas", "Z" + row, o.doneX || null), checks, `${what}: peças feitas`, "Y" + row);
    o.doneX = v;
    if (!DATA.hasDoneCol) stage("Encomendas", "Z1", "Já feitas", null, [], "Cabeçalho da coluna Z (Já feitas)", "Y1");
  }
  savePending();
}
function editProduct(row, field, raw) {
  const p = DATA.products.find(x => x.row === row); if (!p) return;
  const checks = [{ ref: "A" + row, expect: p.name }], what = `Produto ${p.name} (${p.code})`;
  if (field === "grams") { const v = Math.max(0, toNum(raw) || 0); stage("Produtos", "C" + row, v, origOf("Produtos", "C" + row, p.grams), checks, `${what}: peso`); p.grams = v; }
  if (field === "hours") { const h = parseHours(raw), v = h ? fmtHours(h) : "0"; stage("Produtos", "D" + row, v, origOf("Produtos", "D" + row, p.hoursText), checks, `${what}: horas`); p.hoursText = v; }
  if (field === "qty") { const v = Math.max(0, Math.round(toNum(raw) || 0)); stage("Produtos", "F" + row, v, origOf("Produtos", "F" + row, p.qty), checks, `${what}: quantidade`); p.qty = v; }
}
function editParam(key, raw) {
  const def = PARAMS.find(p => p.key === key), p = DATA.params[key]; if (!p || p.row == null) return;
  let v = toNum(raw); if (!isFinite(v)) v = 0; if (def.pct) v = v / 100;
  stage("Parâmetros", "B" + p.row, v, origOf("Parâmetros", "B" + p.row, p.value), [{ ref: "A" + p.row, expect: p.label }], `Parâmetros: ${def.title}`);
  p.value = v;
}
function editWear(row, field, raw) {
  const w = DATA.wear.find(x => x.row === row); if (!w) return;
  const v = Math.max(0, toNum(raw) || 0), col = field === "cost" ? "C" : "D";
  stage("Parâmetros", col + row, v, origOf("Parâmetros", col + row, w[field]), [{ ref: "A" + row, expect: w.label }], `Desgaste ${w.label}: ${field === "cost" ? "custo" : "duração"}`);
  w[field] = v;
}
function editWearDirect(raw) {
  const w = DATA.wearDirect; if (w.row == null) return; const v = Math.max(0, toNum(raw) || 0);
  stage("Parâmetros", "B" + w.row, v, origOf("Parâmetros", "B" + w.row, w.value), [{ ref: "A" + w.row, expect: w.label }], "Parâmetros: desgaste por hora");
  w.value = v;
}

// =====================================================================
// cálculos
// =====================================================================
function settings() {
  const P = DATA.params, wearH = DATA.wear.length ? sum(DATA.wear, w => w.hours > 0 ? w.cost / w.hours : 0) : DATA.wearDirect.value;
  return { basis: localStorage.getItem("prod3d.basis") || "max", fail: P.fail.value, rate: P.rate.value, watts: P.watts.value, kwh: P.kwh.value, vat: P.vat.value, wear: wearH };
}
const elecPerHour = s => s.watts / 1000 * s.kwh * (1 + s.vat);
function priceFor(code, basis) {
  const list = DATA.purchases.filter(p => p.code === code && isFinite(p.price)); if (!list.length) return null;
  if (basis === "avg") { const q = sum(list, p => p.qty || 1); return sum(list, p => (p.qty || 1) * p.price) / q; }
  if (basis === "last") return list.slice().sort((a, b) => a.date - b.date).at(-1).price;
  return Math.max(...list.map(p => p.price));
}
const matByCode = code => DATA.materials.find(m => m.code === code);
const matLabel = m => m ? `${m.type} ${m.color}${m.brand ? " (" + m.brand + ")" : ""}` : "";
function pieceCost(code, grams, hours, labourMin, s) {
  const m = code ? matByCode(code) : null, bob = m ? priceFor(m.code, s.basis) : null;
  const perKg = m && bob != null ? bob / m.kg : 0, gUsed = grams * (1 + s.fail);
  const fil = gUsed * perKg / 1000, elec = hours * elecPerHour(s), wear = hours * s.wear, labour = labourMin / 60 * s.rate;
  return { m, bob, perKg, gUsed, fil, elec, wear, labour, total: fil + elec + wear + labour, noPrice: !!m && bob == null };
}
const orderState = o => o.state || "Sem estado";
const orderDone = o => FINISHED.has(o.state) ? o.qty : Math.min(o.qty, o.doneX || 0);
// filamento que está fisicamente na prateleira: comprado − peças já impressas − testes
function shelfG(code, s) {
  const m = matByCode(code); if (!m) return NaN;
  const bought = sum(DATA.purchases.filter(p => p.code === code), p => p.qty) * m.kg * 1000;
  const printed = sum(DATA.orders.filter(o => o.code === code && o.state !== "Cancelada"), o => orderDone(o) * o.grams * (1 + s.fail));
  const tests = sum(DATA.tests.filter(t => t.code === code), t => t.grams);
  return bought - printed - tests;
}
function stockPill(st, need, m) {
  if (!isFinite(st)) return "";
  const minG = m && isFinite(m.minStock) ? m.minStock * m.kg * 1000 : 0;
  return st < need ? `<span class="pill bad">Prateleira ${num(st, 0)} g</span>` : st - need <= minG ? `<span class="pill warn">Prateleira ${num(st, 0)} g</span>` : `<span class="pill ok">Prateleira ${num(st, 0)} g</span>`;
}

const COM_C = n => `IF($B${n}="","",IFERROR(INDEX(Materiais!$B$2:$B$98,MATCH($B${n},Materiais!$A$2:$A$98,0))&" "&INDEX(Materiais!$D$2:$D$98,MATCH($B${n},Materiais!$A$2:$A$98,0))&" ("&INDEX(Materiais!$C$2:$C$98,MATCH($B${n},Materiais!$A$2:$A$98,0))&")","⚠ Código não existe"))`;
const COM_G = n => `IF($B${n}="","",N(E${n})*N(F${n}))`;
let ST_INIT_FOR = null;
function reservedG(code, s) { return sum(DATA.orders.filter(o => o.code === code && !INACTIVE.has(o.state)), o => (o.qty - orderDone(o)) * o.grams * (1 + s.fail)); }
function stockRows() {
  const s = settings();
  return DATA.materials.map(m => {
    const shelf = shelfG(m.code, s), res = reservedG(m.code, s), free = shelf - res, kgG = m.kg * 1000;
    const minG = isFinite(m.minStock) ? m.minStock * kgG : 0;
    const ps = DATA.purchases.filter(p => p.code === m.code), last = ps.slice().sort((a, b) => (a.date || 0) - (b.date || 0)).at(-1);
    const status = free < 0 ? "bad" : free <= minG ? "warn" : "ok";
    return { m, shelf, res, free, minG, kgG, last, max: priceFor(m.code, "max"), avg: priceFor(m.code, "avg"), status };
  });
}
function nextMatCode(type) {
  const pre = String(type || "PLA").trim().toUpperCase(), re = new RegExp("^" + pre.replace(/[^A-Z0-9]/g, "") + "-(\\d+)$", "i");
  const nums = DATA.materials.map(m => re.exec(m.code)).filter(Boolean).map(x => +x[1]);
  return `${pre}-${String((nums.length ? Math.max(...nums) : 0) + 1).padStart(3, "0")}`;
}
// volta a gerar todas as escritas das compras e materiais novos (as linhas dependem umas das outras)
function syncStockStaging() {
  for (const [k, ch] of [...PENDING]) if (ch.tag === "compra" || ch.tag === "material") PENDING.delete(k);
  const I = DATA.stockInfo;
  DATA.materials.filter(m => m.isNew).forEach((m, i) => {
    const r = I.matLastRow + 1 + i, checks = [{ ref: "A" + r, expect: "" }], desc = `Filamento novo ${m.code}`;
    const cells = { A: m.code, B: m.type, C: m.brand, D: m.color, E: m.kg, F: m.supplier, J: m.minStock };
    for (const [col, v] of Object.entries(cells)) if (v !== "" && v != null && !(typeof v === "number" && !isFinite(v))) stage("Materiais", col + r, v, null, checks, desc, col + I.matLastRow, undefined, "material");
  });
  const news = DATA.purchases.filter(p => p.isNew); if (!news.length) return;
  const base = I.comTotalRow || I.comLastRow + 1, from = c => c + I.comLastRow;
  if (I.comTotalRow) {   // o total desce para depois das compras novas (primeiro, para copiar o estilo antes de a linha antiga ser usada)
    const tr = I.comTotalRow + news.length;
    stage("Compras", "G" + tr, null, null, [{ ref: "B" + tr, expect: "" }], "Linha do total das compras", "G" + I.comTotalRow, { formula: `SUM(G2:G${tr - 1})`, forceStyle: true }, "compra");
  }
  news.forEach((p, k) => {
    const r = base + k, desc = `Compra ${p.code} (${fmtDate(p.date)})`;
    const checks = [{ ref: "B" + r, expect: "" }]; if (r === I.comTotalRow) checks.push({ ref: "G" + r, isFormula: true });
    const cells = { A: p.date, B: p.code, D: p.supplier, E: p.qty, F: p.price, H: p.notes, I: p.payer };
    for (const [col, v] of Object.entries(cells)) if (v !== "" && v != null) stage("Compras", col + r, v, null, checks, desc, from(col), { forceStyle: true }, "compra");
    if (p.other) stage("Compras", "C" + r, p.desc || p.code, null, checks, desc, from("C"), { forceStyle: true }, "compra");
    else if (I.comFormulas.C) stage("Compras", "C" + r, null, null, checks, desc, from("C"), { formula: COM_C(r), forceStyle: true }, "compra");
    if (I.comFormulas.G) stage("Compras", "G" + r, null, null, checks, desc, from("G"), { formula: COM_G(r), forceStyle: true, replaceFormula: r === I.comTotalRow }, "compra");
  });
}

// =====================================================================
// separador DINHEIRO (tudo calculado na app a partir dos dados; o Excel não é alterado)
// =====================================================================
const serialDate = n => typeof n === "number" ? new Date(Math.round((n - 25569) * 86400000)) : null;
const monthKey = d => d.getFullYear() * 12 + d.getMonth();
const monthName = k => new Date(Math.floor(k / 12), k % 12, 1).toLocaleDateString("pt-PT", { month: "short", year: "numeric" });
const NOT_SOLD = new Set(["Cancelada", "Orçamento"]);
function money() {
  const s = settings(), M = DATA.money, near = (a, b) => Math.abs(a - b) < 0.006;
  const lines = DATA.orders.map(o => {
    const c = pieceCost(o.code, o.grams, parseHours(o.hoursText), o.labour, s);
    const rev = o.qty * o.price, cost = o.qty * (c.total + o.pack);
    return { o, rev, cost, profit: rev - cost, d: serialDate(o.date) };
  });
  const live = lines.filter(l => l.o.state !== "Cancelada");
  // pedidos agrupados por nº
  const ordersMap = new Map();
  for (const l of live) {
    if (!ordersMap.has(l.o.id)) ordersMap.set(l.o.id, { id: l.o.id, client: l.o.client, d: l.d, lines: [], rev: 0, cost: 0 });
    const g = ordersMap.get(l.o.id); g.lines.push(l); g.rev += l.rev; g.cost += l.cost;
  }
  const orders = [...ordersMap.values()].map(g => {
    const st = [...new Set(g.lines.map(l => orderState(l.o)))];
    const paidLines = g.lines.filter(l => l.o.paid === "Sim"), recv = [...new Set(paidLines.map(l => l.o.recv).filter(Boolean))];
    return { ...g, profit: g.rev - g.cost, states: st, sold: g.lines.some(l => !NOT_SOLD.has(l.o.state)),
      paid: paidLines.length === g.lines.length ? "Sim" : paidLines.length ? "Parcial" : g.lines.some(l => l.o.paid === "Não") ? "Não" : "",
      unpaid: sum(g.lines.filter(l => l.o.paid !== "Sim" && !NOT_SOLD.has(l.o.state)), l => l.rev), recv };
  });
  // testes e ofertas (custo sem taxa de falha, como no Excel)
  const s0 = { ...s, fail: 0 };
  const tests = DATA.tests.map(t => ({ ...t, d: serialDate(t.date), cost: pieceCost(t.code, t.grams, parseHours(t.hoursText), 0, s0).total }));
  // duplicados detetados (só nas contas da app)
  const notes = [];
  const invest = M.invest.map(i => {
    const sameDay = DATA.purchases.filter(p => p.date && p.date === i.date);
    const dup = /^filament/i.test(i.label) && sameDay.length && near(sum(sameDay, p => p.total), i.value);
    if (dup) notes.push(`"${i.label}" (${eur(i.value)}) do investimento são as compras de ${fmtDate(i.date)} que já estão na aba Compras: contam só uma vez no acerto entre sócios.`);
    return { ...i, dup };
  });
  const expenses = M.expenses.filter(e => isFinite(e.value)).map(e => {
    const twin = invest.find(i => !i.dup && i.payer && i.payer === e.payer && near(i.value, e.value));
    if (twin) notes.push(`"${e.desc}" (${eur(e.value)}) está nas outras despesas e no investimento ("${twin.label}"): conta só uma vez.`);
    return { ...e, dup: !!twin };
  });
  const textExp = expenses.filter(e => e.isText && !e.dup);
  if (textExp.length) notes.push(`${textExp.length} valor(es) das outras despesas (aba Sócios) estão escritos como texto e o Excel não os soma (${eur(sum(textExp, e => e.value))}). A app conta-os.`);
  // sócios
  const partners = M.partners.map(p => {
    const fil = sum(DATA.purchases.filter(x => x.payer === p.name), x => x.total);
    const eq = sum(invest.filter(x => !x.dup && x.payer === p.name), x => x.value);
    const other = sum(expenses.filter(x => !x.dup && x.payer === p.name), x => x.value);
    const got = sum(live.filter(l => l.o.paid === "Sim" && l.o.recv === p.name), l => l.rev);
    return { ...p, fil, eq, other, paid: fil + eq + other, got, net: fil + eq + other - got };
  });
  const netTotal = sum(partners, p => p.net); partners.forEach(p => { p.share = netTotal * p.pct; p.diff = p.net - p.share; });
  const noPayer = sum(DATA.purchases.filter(x => !x.payer), x => x.total);
  const noRecv = sum(live.filter(l => l.o.paid === "Sim" && !l.o.recv), l => l.rev);
  // meses
  const today = new Date(), nowK = monthKey(today), startD = serialDate(M.start);
  const sold = live.filter(l => !NOT_SOLD.has(l.o.state));   // orçamentos e canceladas não são vendas
  const keys = [...live.filter(l => l.d).map(l => monthKey(l.d)), ...tests.filter(t => t.d).map(t => monthKey(t.d))];
  const firstK = Math.min(startD ? monthKey(startD) : Infinity, ...keys, nowK);
  const months = [];
  for (let k = firstK; k <= Math.max(nowK, ...keys); k++) {
    const ls = sold.filter(l => l.d && monthKey(l.d) === k), rev = sum(ls, l => l.rev), cost = sum(ls, l => l.cost);
    const fixed = k <= nowK && (!startD || k >= monthKey(startD)) ? M.fixedMonthly : 0, tst = sum(tests.filter(t => t.d && monthKey(t.d) === k), t => t.cost);
    months.push({ k, n: new Set(ls.map(l => l.o.id)).size, rev, cost, gross: rev - cost, fixed, tests: tst, net: rev - cost - fixed - tst });
  }
  const yearRev = sum(sold.filter(l => l.d && l.d.getFullYear() === M.year), l => l.rev);
  const gross = sum(sold, l => l.profit), fixedAll = sum(months, m => m.fixed), testsAll = sum(tests, t => t.cost);
  const investTotal = sum(M.invest, i => i.value), net = gross - fixedAll - testsAll;
  return { lines, orders, partners, netTotal, noPayer, noRecv, months, notes, investTotal, net, gross, fixedAll, testsAll, yearRev,
    soldRev: sum(sold, l => l.rev), soldProfit: sum(sold, l => l.profit), unpaid: sum(orders, o => o.unpaid), tests, invest };
}

function groupedProducts() {
  const out = []; let last = null;
  for (const p of DATA.products) {
    const h = parseHours(p.hoursText);
    if (last && last.name === p.name && last.lastRow === p.row - 1) { last.fils.push({ code: p.code, grams: p.grams }); last.hours = Math.max(last.hours, h); last.lastRow = p.row; continue; }
    last = { name: p.name, fils: [{ code: p.code, grams: p.grams }], hours: h, units: 1, size: p.size, lastRow: p.row }; out.push(last);
  }
  return out;
}
// peças das encomendas ativas: uma linha com horas + as linhas seguintes da mesma encomenda com 0 h (mesmo prato)
const INACTIVE = new Set(["Pronta", "Entregue", "Cancelada"]);
const EDIT_KEEP = new Set();   // linhas que mudaram de estado no Editar dados nesta visita
function activePlates() {
  const out = []; let last = null;
  for (const o of [...DATA.orders].sort((a, b) => a.row - b.row)) {
    const h = parseHours(o.hoursText);
    if (last && last.id === o.id && last.lastRow === o.row - 1 && !h) { last.lines.push(o); last.lastRow = o.row; continue; }
    last = { id: o.id, client: o.client, hours: h, lines: [o], lastRow: o.row }; out.push(last);
  }
  return out.map(p => {
    const live = p.lines.filter(o => !INACTIVE.has(o.state));
    const left = Math.max(0, ...live.map(o => o.qty - orderDone(o)));
    const names = [...new Set(p.lines.map(o => o.product.trim()))];
    return { ...p, live, left, name: names.join(" + "), state: (live[0] || p.lines[0]).state || "Sem estado", key: p.lines[0].row };
  }).filter(p => p.live.length && p.left > 0);
}

const normName = s => String(s || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/\s+/g, " ").trim();
function suggestPrice(name) {
  const n = normName(name), c = DATA.catalog.find(x => normName(x.name) === n); if (c) return { price: c.price, from: "Catálogo" };
  const ls = DATA.orders.filter(o => normName(o.product) === n && o.price > 0); if (!ls.length) return { price: 0, from: "" };
  const lastId = ls.slice().sort((a, b) => (b.date || 0) - (a.date || 0) || b.row - a.row)[0].id;
  return { price: Math.round(sum(ls.filter(o => o.id === lastId), o => o.price) * 100) / 100, from: `encomenda ${lastId}` };
}
function nextOrderId() {
  const nums = DATA.orders.map(o => /^E(\d+)$/i.exec(o.id)).filter(Boolean).map(m => +m[1]);
  return "E" + String((nums.length ? Math.max(...nums) : 0) + 1).padStart(3, "0");
}
const todayISO = () => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); };
const isoToSerial = iso => { const [y, m, d] = iso.split("-").map(Number); return Date.UTC(y, m - 1, d) / 86400000 + 25569; };
const findClient = name => (DATA.clients || []).find(c => normName(c.name) === normName(name));
