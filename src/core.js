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
  { key: "kwh", label: "preço da eletricidade", title: "Preço da eletricidade", unit: "€/kWh", def: 0.1711 },
  { key: "vat", label: "iva da eletricidade", title: "IVA da eletricidade", unit: "%", pct: true, def: 0.23 },
  { key: "machine", label: "custo da máquina por hora", title: "Custo da máquina por hora", unit: "€/h", def: 0 },
  { key: "margin", label: "margem padrão", title: "Margem padrão", unit: "%", pct: true, def: 0 },
  { key: "mPrinter", label: "preço da impressora", title: "Preço da impressora", unit: "€", def: 0, group: "machine" },
  { key: "mResale", label: "valor de revenda", title: "Valor de revenda no fim", unit: "€", def: 0, group: "machine" },
  { key: "mLife", label: "vida útil", title: "Vida útil", unit: "horas", def: 0, group: "machine" },
  { key: "mWatts", label: "consumo médio", title: "Consumo a imprimir", unit: "W", def: 0, group: "machine" },
  { key: "mOther", label: "outros custos por hora", title: "Outros custos por hora", unit: "€/h", def: 0, group: "machine" },
];
// colunas da aba Encomendas: lidas pelos cabeçalhos da linha 1 (o ficheiro já mudou de formato uma vez)
const normH = s => String(s ?? "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, " ").trim();
const LETTERS = Array.from({ length: 52 }, (_, i) => i < 26 ? String.fromCharCode(65 + i) : "A" + String.fromCharCode(39 + i));
function encColumns(sh) {
  const H = {}; for (const L of LETTERS) { const v = sh.get(L + "1"); if (v != null) H[L] = normH(v); }
  const find = test => Object.keys(H).find(L => test(H[L])) || null;
  const fils = [];
  for (let i = 1; i <= 6; i++) {
    const code = find(h => h === "filamento " + i), grams = find(h => h.startsWith("peso " + i));
    if (code && grams) fils.push({ code, grams });
  }
  const c = {
    date: find(h => h === "data"), id: find(h => h.startsWith("n") && h.includes("encomenda")), client: find(h => h.startsWith("cliente")),
    product: find(h => h.startsWith("produto")), qty: find(h => h.startsWith("quantidade")), fils,
    hours: find(h => h.startsWith("horas")), labour: find(h => h.startsWith("tempo de trabalho")), pack: find(h => h.startsWith("embalagem")),
    price: find(h => h.startsWith("preco de venda")), state: find(h => h === "estado"), paid: find(h => h.startsWith("pago")),
    notes: find(h => h.startsWith("notas")), recv: find(h => h.startsWith("recebido")), done: find(h => h.startsWith("ja feit")),
    passed: find(h => h.startsWith("passado")),
  };
  if (c.date && c.id && c.product && c.qty && c.state && fils.length) return { ...c, layout: "novo" };
  // formato antigo (uma linha por cor)
  return { layout: "antigo", date: "A", id: "B", client: "C", product: "D", qty: "F", fils: [{ code: "E", grams: "G" }], hours: "H", labour: "I", pack: "J",
    price: "K", state: "T", paid: "U", notes: "V", recv: "Y", done: String(sh.get("Z1") || "").toLowerCase().includes("feit") ? "Z" : null, doneNew: "Z" };
}
let shownStates = new Set(JSON.parse(localStorage.getItem("prod3d.states") || "null") || ["Sem estado", "Confirmada", "Em produção"]);

async function parseWorkbook(buf, fileName) {
  // como a função N() e as SOMAS do Excel: um número escrito como texto ("1,20€") conta como 0
  const textNums = [];
  const nx = (v, where) => { if (typeof v === "number") return v; if (v != null && v !== "" && isFinite(toNum(v)) && where) textNums.push({ where, text: String(v) }); return 0; };
  const wb = await openWorkbook(buf);
  const sMat = await wb.sheet("materiais"), sCom = await wb.sheet("compras"), sPar = await wb.sheet("parâmetros");
  const sPro = await wb.sheet("produtos"), sEnc = await wb.sheet("encomendas"), sTes = await wb.sheet("testes e ofertas");
  if (!sMat || !sCom || !sEnc) throw new Error("Não encontrei as abas Materiais, Compras e Encomendas neste ficheiro.");
  const g = (s, r) => s ? s.get(r) : undefined;
  const materials = [], matDupes = [], seenMat = new Map();
  for (let r = 2; r <= 1000; r++) {
    const code = g(sMat, "A" + r); if (code == null || String(code).trim() === "") continue;
    const ck = String(code).trim();
    // código repetido (ex.: linhas copiadas no fim da tabela): conta só a primeira linha
    if (seenMat.has(ck)) { matDupes.push({ code: ck, row: r, first: seenMat.get(ck) }); continue; }
    seenMat.set(ck, r);
    materials.push({ row: r, code: String(code).trim(), type: g(sMat, "B" + r) || "", brand: g(sMat, "C" + r) || "", color: g(sMat, "D" + r) || "",
      kg: toNum(g(sMat, "E" + r)) || 1, minStock: toNum(g(sMat, "J" + r)), supplier: String(g(sMat, "F" + r) || "").trim() });
  }
  const matLastRow = Math.max(1, ...materials.map(m => m.row));
  let matFormulaRows = matLastRow; while (sMat.isFormula("I" + (matFormulaRows + 1))) matFormulaRows++;
  // linhas livres (código vazio) que já têm as fórmulas: é aí que entram os filamentos novos
  const matFreeRows = [];
  for (let r = 2; r <= 1000 && matFreeRows.length < 50; r++) {
    const a = g(sMat, "A" + r);
    if ((a == null || String(a).trim() === "") && sMat.isFormula("I" + r)) matFreeRows.push(r);
  }
  const purchases = [];
  for (let r = 2; r <= 3000; r++) {
    const code = g(sCom, "B" + r); if (code == null) continue;
    const qty = nx(g(sCom, "E" + r), "Compras!E" + r), price = nx(g(sCom, "F" + r), "Compras!F" + r), totV = g(sCom, "G" + r), tot = typeof totV === "number" ? totV : NaN;
    purchases.push({ row: r, code: String(code).trim(), date: typeof g(sCom, "A" + r) === "number" ? g(sCom, "A" + r) : 0, qty, price,
      total: isFinite(tot) ? tot : qty * (price || 0), payer: String(g(sCom, "I" + r) || "").trim(), name: String(g(sCom, "C" + r) || "").trim(),
      supplier: String(g(sCom, "D" + r) || "").trim(), notes: String(g(sCom, "H" + r) || "").trim() });
  }
  // linha do total por baixo das compras (B vazio e G com fórmula)
  const comLastRow = Math.max(1, ...purchases.map(p => p.row));
  // linha do total: a primeira linha sem código cuja coluna G tem uma SOMA (fórmulas já estendidas nas linhas vazias não contam)
  let comTotalRow = null; for (let r = comLastRow + 1; r <= 600; r++) if (sCom.get("B" + r) == null && /^\s*SUM\(/i.test(sCom.formulaText("G" + r))) { comTotalRow = r; break; }
  const comFormulas = { C: sCom.isFormula("C" + comLastRow), G: sCom.isFormula("G" + comLastRow) };
  // colunas que a app não pode escrever (cabeçalho a preto), por aba
  const protectedCols = {};
  for (const [nm, sh] of [["Materiais", sMat], ["Compras", sCom], ["Encomendas", sEnc], ["Produtos", sPro], ["Clientes", await wb.sheet("clientes")]]) {
    if (!sh) continue; protectedCols[nm] = LETTERS.filter(L => sh.isProtected(L + "2") && sh.get(L + "1") != null);
  }
  // testes, ofertas e encomendas internas: gastam filamento e contam como custo, mas não são vendas
  const tests = [];
  async function readUsage(sheetName, kind) {
    const sh = await wb.sheet(sheetName); if (!sh) return;
    const H = {}; for (const L of LETTERS) { const v = sh.get(L + "1"); if (v != null) H[L] = normH(v); }
    const col = t => Object.keys(H).find(L => t(H[L]));
    const cDate = col(h => h === "data"), cCode = col(h => h.startsWith("codigo")), cG = col(h => h.startsWith("peso")), cH = col(h => h.startsWith("horas")),
      cType = col(h => h === "tipo"), cDesc = col(h => h.startsWith("descri")), cId = col(h => h.startsWith("n") && h.includes("encomenda"));
    if (!cCode || !cG) return;
    for (let r = 2; r <= 3000; r++) {
      const code = sh.get(cCode + r); if (code == null) continue; const gr = nx(sh.get(cG + r), sheetName + "!" + cG + r);
      tests.push({ kind, code: String(code).trim(), grams: gr, date: cDate ? sh.get(cDate + r) : null, hoursText: cH ? sh.get(cH + r) ?? "" : "",
        type: cType ? sh.get(cType + r) || "" : "", desc: (cId && sh.get(cId + r) ? sh.get(cId + r) + " · " : "") + (cDesc ? sh.get(cDesc + r) || "" : "") });
    }
  }
  await readUsage("testes e ofertas", "teste");
  await readUsage("encomendas internas", "interna");

  // dinheiro: investimento, sócios, custos fixos (aba Parâmetros) e outras despesas (aba Sócios)
  const money = { account: "", movements: [], start: null, year: new Date().getFullYear(), vatLimit: 15000, vatTol: 18750, fixedMonthly: 0, invest: [], partners: [], expenses: [] };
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
      if (sec === "inv") { if (low.startsWith("total")) { sec = ""; continue; } const raw = g(sPar, "C" + r); if (raw == null || raw === "") continue; const v = nx(raw, "Parâmetros!C" + r); if (a) money.invest.push({ row: r, label: a, date: b, value: v, payer: String(g(sPar, "E" + r) || "").trim() }); }
      if (sec === "soc") { if (!a || low.startsWith("total")) { sec = ""; continue; } money.partners.push({ name: a, pct: toNum(b) || 0 }); }
      if (low.startsWith("conta do neg") && !money.account) money.account = a;
    }
  }
  const sSoc = await wb.sheet("sócios");
  if (sSoc) {
    let on = false;
    for (let r = 1; r <= 400; r++) {
      const a = String(g(sSoc, "A" + r) ?? "").trim().toLowerCase(), b = String(g(sSoc, "B" + r) ?? "").trim().toLowerCase();
      if (!on) { if (a === "data" && b.startsWith("descri")) on = true; continue; }
      // à direita: De / Para / Tipo / Valor (transferências entre sócios e levantamentos de lucros)
      const mv = g(sSoc, "K" + r);
      if (mv != null && mv !== "") {
        const from = String(g(sSoc, "H" + r) || "").trim(), to = String(g(sSoc, "I" + r) || "").trim(), type = String(g(sSoc, "J" + r) || "").trim();
        if ((from || to) && isFinite(toNum(mv))) money.movements.push({ row: r, date: g(sSoc, "G" + r), from, to, type, value: toNum(mv), notes: g(sSoc, "L" + r) || "" });
      }
      const v = g(sSoc, "C" + r); if (v == null || v === "") continue;
      money.expenses.push({ row: r, date: g(sSoc, "A" + r), desc: g(sSoc, "B" + r) || "", value: nx(v, "Sócios!C" + r), isText: typeof v !== "number", payer: String(g(sSoc, "D" + r) || "").trim() });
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
      for (const p of PARAMS) if (low.startsWith(p.label) && params[p.key].row == null) params[p.key] = { value: nx(g(sPar, "B" + r), "Parâmetros!B" + r), row: r, label, locked: sPar.isFormula("B" + r) };
      if (low.startsWith("desgaste") && wearDirect.row == null) wearDirect = { value: toNum(g(sPar, "B" + r)) || 0, row: r, label, locked: sPar.isFormula("B" + r) };
    }
  }
  const products = [];
  if (sPro) {
    const H = {}; for (const L of LETTERS) { const v = sPro.get(L + "1"); if (v != null) H[L] = normH(v); }
    const col = t => Object.keys(H).find(L => t(H[L])) || null;
    const pc = { name: col(h => h === "produto") || "A", hours: col(h => h.startsWith("horas")) || "D", qty: col(h => h === "quantidade") || "F", size: col(h => h.startsWith("tamanho")) || "G", fils: [] };
    for (let i = 1; i <= 6; i++) {
      const code = col(h => i === 1 ? h === "codigo filamento" || h === "codigo filamento 1" : h === "codigo filamento " + i);
      const grams = col(h => i === 1 ? h === "peso (g)" || h.startsWith("peso 1") : h.startsWith("peso " + i));
      if (code && grams) pc.fils.push({ code, grams });
    }
    if (!pc.fils.length) pc.fils.push({ code: "B", grams: "C" });
    for (let r = 2; r <= 1000; r++) {
      const name = g(sPro, pc.name + r); if (name == null) continue;
      const fils = pc.fils.map(f => ({ code: String(g(sPro, f.code + r) || "").trim(), grams: toNum(g(sPro, f.grams + r)) || 0 })).filter((f, i) => i === 0 || f.code || f.grams);
      products.push({ row: r, name: String(name).trim(), fils, code: fils[0].code, grams: fils[0].grams, hoursText: g(sPro, pc.hours + r) ?? "", qty: toNum(g(sPro, pc.qty + r)) || 0, size: g(sPro, pc.size + r) ?? "",
        lock: { C: sPro.isFormula(pc.fils[0].grams + r), D: sPro.isFormula(pc.hours + r), F: sPro.isFormula(pc.qty + r) } });
    }
    var proCols = pc;
  }
  const enc = encColumns(sEnc), E = (k, r) => enc[k] ? g(sEnc, enc[k] + r) : undefined, Ef = (k, r) => !!enc[k] && sEnc.isFormula(enc[k] + r);
  const orders = [];
  for (let r = 2; r <= 5000; r++) {
    if (E("date", r) == null && E("id", r) == null && E("product", r) == null) continue;
    const fils = enc.fils.map(f => ({ code: String(g(sEnc, f.code + r) || "").trim(), grams: nx(g(sEnc, f.grams + r), "Encomendas!" + f.grams + r), lock: sEnc.isFormula(f.grams + r) }))
      .filter((f, i) => i === 0 || f.code || f.grams);
    orders.push({ row: r, date: E("date", r), id: String(E("id", r) ?? "").trim() || "(sem nº)", client: E("client", r) || "", product: String(E("product", r) || "").trim(),
      fils, code: fils[0] ? fils[0].code : "", grams: fils[0] ? fils[0].grams : 0, qty: nx(E("qty", r), "Encomendas!" + enc.qty + r), hoursText: E("hours", r) ?? "",
      labour: nx(E("labour", r), enc.labour && "Encomendas!" + enc.labour + r), state: String(E("state", r) || "").trim(), notes: E("notes", r) || "", doneX: toNum(E("done", r)) || 0,
      pack: nx(E("pack", r), enc.pack && "Encomendas!" + enc.pack + r), price: nx(E("price", r), enc.price && "Encomendas!" + enc.price + r), paid: String(E("paid", r) || "").trim(), recv: String(E("recv", r) || "").trim(),
      passed: String(E("passed", r) || "").trim(),
      lock: { qty: Ef("qty", r), hours: Ef("hours", r), state: Ef("state", r), done: Ef("done", r), paid: Ef("paid", r), recv: Ef("recv", r), grams: fils[0] ? fils[0].lock : false } });
  }
  const hasDoneCol = !!enc.done;
  // até onde a aba Encomendas tem fórmulas preparadas
  const encFormulaRows = Math.max(1, ...[...sEnc.formulas].map(k => splitRef(k)[1]));
  // clientes e catálogo (preços praticados)
  const clients = [], sCli = await wb.sheet("clientes");
  // lista contínua a partir da linha 2 (abaixo da lista há uma nota de instruções)
  let clientRows = 1;
  let clientFormulaRows = 302;
  if (sCli) {
    for (let r = 2; r <= 1000; r++) { const n = g(sCli, "A" + r); if (n == null || !String(n).trim()) break; clients.push({ row: r, name: String(n).trim(), contact: String(g(sCli, "C" + r) ?? "") }); clientRows = r; }
    const fr = [...sCli.formulas].map(k => splitRef(k)[1]); if (fr.length) clientFormulaRows = Math.max(...fr);
  }
  const catalog = [];
  for (const name of Object.keys(wb.paths).filter(n => n.startsWith("catálogo") || n.startsWith("catalogo"))) {
    const sc = await wb.sheet(name);
    for (let r = 2; r <= 1000; r++) { const n = g(sc, "A" + r), p = toNum(g(sc, "C" + r)); if (n != null && String(n).trim() && isFinite(p)) catalog.push({ name: String(n).trim(), price: p }); }
  }
  const lastOrderRow = Math.max(1, ...orders.map(o => o.row));
  return { textNums, proCols: typeof proCols !== "undefined" ? proCols : null, materials, purchases, tests, params, wear, wearDirect, products, orders, hasDoneCol, enc, encFormulaRows, clientFormulaRows, money, clients, clientRows, catalog, lastOrderRow,
    protectedCols, matDupes, stockInfo: { matLastRow, matFormulaRows, matFreeRows, matTplRow: materials.length ? materials[materials.length - 1].row : 2, comLastRow, comTotalRow, comFormulas }, fileName, loadedAt: Date.now() };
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
  const C = DATA.enc, L = { qty: C.qty, grams: C.fils[0].grams, hours: C.hours, paid: C.paid, recv: C.recv, state: C.state, done: C.done || C.doneNew };
  const checks = [{ ref: C.id + row, expect: o.id === "(sem nº)" ? "" : o.id }, { ref: C.product + row, expect: o.product }];
  const what = `${o.id} · ${o.product}`;
  const ref = f => L[f] + row;
  if (field === "qty") { const v = Math.max(0, Math.round(toNum(raw) || 0)); stage("Encomendas", ref("qty"), v, origOf("Encomendas", ref("qty"), o.qty), checks, `${what}: quantidade`); o.qty = v; if (o.doneX > v) editOrder(row, "done", v); }
  if (field === "grams") { const v = Math.max(0, toNum(raw) || 0); stage("Encomendas", ref("grams"), v, origOf("Encomendas", ref("grams"), o.grams), checks, `${what}: peso`); o.grams = v; if (o.fils[0]) o.fils[0].grams = v; }
  if (field === "hours") { const h = parseHours(raw), v = h ? fmtHours(h) : "0"; stage("Encomendas", ref("hours"), v, origOf("Encomendas", ref("hours"), o.hoursText), checks, `${what}: horas`); o.hoursText = v; }
  if (field === "paid") { const v = raw || ""; stage("Encomendas", ref("paid"), v || null, origOf("Encomendas", ref("paid"), o.paid || null), checks, `${what}: pago?`, L.paid + "2"); o.paid = v; }
  if (field === "recv") { const v = raw || ""; stage("Encomendas", ref("recv"), v || null, origOf("Encomendas", ref("recv"), o.recv || null), checks, `${what}: recebido por`, L.recv + "2"); o.recv = v; }
  if (field === "passed" && C.passed) { const v = raw || ""; stage("Encomendas", C.passed + row, v || null, origOf("Encomendas", C.passed + row, o.passed || null), checks, `${what}: passado p/ conta do negócio`, C.passed + "2"); o.passed = v; }
  if (field === "state") { const v = raw || ""; stage("Encomendas", ref("state"), v || null, origOf("Encomendas", ref("state"), o.state), checks, `${what}: estado`); o.state = v; }
  if (field === "done") {
    const v = Math.min(o.qty, Math.max(0, Math.round(toNum(raw) || 0)));
    stage("Encomendas", ref("done"), v || null, origOf("Encomendas", ref("done"), o.doneX || null), checks, `${what}: peças feitas`, L.recv ? L.recv + row : null);
    o.doneX = v;
    if (!DATA.hasDoneCol) stage("Encomendas", L.done + "1", "Já feitas", null, [], "Cabeçalho da coluna Já feitas", L.recv + "1");
  }
  savePending();
}
// peso da cor i (0 = 1.ª) de uma linha da aba Encomendas, por peça
function editOrderFilGrams(row, i, raw) {
  const o = DATA.orders.find(x => x.row === row), C = DATA.enc; if (!o || !C.fils[i]) return;
  const f = filsOf(o)[i]; if (!f || f.lock) return;
  const ref = C.fils[i].grams + row, v = Math.round(Math.max(0, toNum(raw) || 0) * 100) / 100;
  const checks = [{ ref: C.id + row, expect: o.id === "(sem nº)" ? "" : o.id }, { ref: C.product + row, expect: o.product }];
  stage("Encomendas", ref, v, origOf("Encomendas", ref, f.grams), checks, `${o.id} · ${o.product}: peso ${i + 1}.ª cor`);
  f.grams = v; if (i === 0) o.grams = v; savePending();
}
// tamanho (mm) de um produto do catálogo (aba Produtos)
function editProductSize(row, raw) {
  const p = DATA.products.find(x => x.row === row), pc = DATA.proCols; if (!p || !pc || !pc.size) return;
  const t = String(raw ?? "").trim(), v = t === "" ? null : isFinite(toNum(t)) ? toNum(t) : t;
  stage("Produtos", pc.size + row, v, origOf("Produtos", pc.size + row, p.size === "" ? null : p.size), [{ ref: pc.name + row, expect: p.name }], `Produto ${p.name}: tamanho`);
  p.size = v ?? ""; savePending();
}
// pesos/horas foram postos para as N peças juntas (ex.: prato inteiro): divide tudo por N para ficar por peça, como a aba Encomendas espera
function splitOrderPerPiece(row, n) {
  const o = DATA.orders.find(x => x.row === row); if (!o || !(n > 1)) return false;
  const C = DATA.enc, r2 = v => Math.round(v * 100) / 100;
  const checks = [{ ref: C.id + row, expect: o.id === "(sem nº)" ? "" : o.id }, { ref: C.product + row, expect: o.product }], what = `${o.id} · ${o.product}`;
  filsOf(o).forEach((f, i) => {
    if (!f.code || !(f.grams > 0) || !C.fils[i] || (i === 0 && o.lock && o.lock.grams)) return;
    const ref = C.fils[i].grams + row, v = r2(f.grams / n);
    stage("Encomendas", ref, v, origOf("Encomendas", ref, f.grams), checks, `${what}: peso ${i + 1}.ª cor por peça`);
    f.grams = v; if (i === 0) o.grams = v;
  });
  const h = parseHours(o.hoursText);
  if (h && !(o.lock && o.lock.hours)) { const v = fmtHours(h / n); stage("Encomendas", C.hours + row, v, origOf("Encomendas", C.hours + row, o.hoursText), checks, `${what}: horas por peça`); o.hoursText = v; }
  savePending(); return true;
}
function editProduct(row, field, raw) {
  const p = DATA.products.find(x => x.row === row); if (!p) return;
  const pc = DATA.proCols || { name: "A", hours: "D", qty: "F", fils: [{ grams: "C" }] }, G = pc.fils[0].grams, Hh = pc.hours, Q = pc.qty;
  const checks = [{ ref: pc.name + row, expect: p.name }], what = `Produto ${p.name} (${p.code})`;
  if (field === "grams") { const v = Math.max(0, toNum(raw) || 0); stage("Produtos", G + row, v, origOf("Produtos", G + row, p.grams), checks, `${what}: peso`); p.grams = v; if (p.fils && p.fils[0]) p.fils[0].grams = v; }
  if (field === "hours") { const h = parseHours(raw), v = h ? fmtHours(h) : "0"; stage("Produtos", Hh + row, v, origOf("Produtos", Hh + row, p.hoursText), checks, `${what}: horas`); p.hoursText = v; }
  if (field === "qty") { const v = Math.max(0, Math.round(toNum(raw) || 0)); stage("Produtos", Q + row, v, origOf("Produtos", Q + row, p.qty), checks, `${what}: quantidade`); p.qty = v; }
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
  const P = DATA.params;
  // se o Excel tem "Custo da máquina por hora", é esse valor que conta (luz + desgaste juntos), como nas fórmulas do Excel
  const machine = P.machine && P.machine.row != null;
  // quando o Excel tem a conta detalhada (depreciação + eletricidade + outros), refaz-se aqui para as alterações contarem logo
  const detail = machine && P.mLife && P.mLife.row != null && P.mWatts && P.mWatts.row != null;
  // eletricidade por hora: valor da app (Definições), por defeito 0,05 €/h = 200 W × 0,25 €/kWh, o pior caso
  const elecH = detail ? P.mWatts.value / 1000 * P.kwh.value : 0;   // = "Eletricidade por hora" da aba Parâmetros
  const machineH = detail ? (P.mLife.value > 0 ? (P.mPrinter.value - P.mResale.value) / P.mLife.value : 0) + elecH + (P.mOther.row != null ? P.mOther.value : 0) : machine ? P.machine.value : 0;
  const wearH = machine ? machineH : DATA.wear.length ? sum(DATA.wear, w => w.hours > 0 ? w.cost / w.hours : 0) : DATA.wearDirect.value;
  return { basis: "avg", fail: P.fail.value, rate: P.rate.value, watts: P.watts.value, kwh: P.kwh.value, vat: P.vat.value,
    wear: wearH, machine, machineDetail: detail, elecH, margin: P.margin ? P.margin.value : 0 };
}
const elecPerHour = s => s.machine ? 0 : s.watts / 1000 * s.kwh * (1 + s.vat);
function priceFor(code, basis) {
  const list = DATA.purchases.filter(p => p.code === code); if (!list.length) return null;
  if (basis === "avg") { const q = sum(list, p => p.qty || 0); return q ? sum(list, p => p.total || 0) / q : null; }   // = coluna "Preço médio" da aba Materiais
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
// custo de uma linha de encomenda por peça: todas as cores + máquina + mão-de-obra (embalagem à parte)
function lineCost(o, s) {
  const fils = (o.fils && o.fils.length ? o.fils : [{ code: o.code, grams: o.grams }]).filter((f, i) => i === 0 || f.code || f.grams);
  const parts = fils.map(f => ({ ...f, ...pieceCost(f.code, f.grams, 0, 0, s) })), mach = pieceCost("", 0, parseHours(o.hoursText), o.labour || 0, s);
  const fil = sum(parts, p => p.fil);
  return { parts, m: parts[0] ? parts[0].m : null, fil, elec: mach.elec, wear: mach.wear, labour: mach.labour, total: fil + mach.elec + mach.wear + mach.labour,
    gUsed: sum(parts, p => p.gUsed), grams: sum(parts, p => p.grams || 0), noPrice: parts.some(p => p.noPrice) };
}
const filsOf = o => o.fils && o.fils.length ? o.fils : [{ code: o.code, grams: o.grams }];
const gramsFor = (o, code) => sum(filsOf(o).filter(f => f.code === code), f => f.grams || 0);
const orderState = o => o.state || "Sem estado";
const orderDone = o => FINISHED.has(o.state) ? o.qty : Math.min(o.qty, o.doneX || 0);
// stock como na aba Materiais: bobines compradas − encomendas Em produção/Pronta/Entregue (quantidade toda, com falha) − testes e ofertas
function shelfG(code, s) {
  const m = matByCode(code); if (!m) return NaN;
  const bought = sum(DATA.purchases.filter(p => p.code === code), p => p.qty) * m.kg * 1000;
  const printed = sum(DATA.orders.filter(o => DEDUCTED.has(o.state)), o => o.qty * gramsFor(o, code) * (1 + s.fail));
  const tests = sum(DATA.tests.filter(t => t.code === code && t.kind !== "interna"), t => t.grams);
  return bought - printed - tests;
}
// filamento que uma linha ainda vai gastar (as que estão Em produção/Pronta/Entregue já foram descontadas pelo Excel)
const toUseG = (o, code, s) => DEDUCTED.has(o.state) || o.state === "Cancelada" || o.state === "Orçamento" ? 0 : (o.qty - orderDone(o)) * gramsFor(o, code) * (1 + s.fail);
function stockPill(st, need, m) {
  if (!isFinite(st)) return "";
  const minG = m && isFinite(m.minStock) ? m.minStock * m.kg * 1000 : 0;
  return st < need ? `<span class="pill bad">Prateleira ${num(st, 0)} g</span>` : st - need <= minG ? `<span class="pill warn">Prateleira ${num(st, 0)} g</span>` : `<span class="pill ok">Prateleira ${num(st, 0)} g</span>`;
}

let ST_INIT_FOR = null;
function reservedG(code, s) { return sum(DATA.orders, o => toUseG(o, code, s)); }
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
    const r = (I.matFreeRows || [])[i] || (I.matLastRow + 1 + i), checks = [{ ref: "A" + r, expect: "" }], desc = `Filamento novo ${m.code}`;
    const cells = { A: m.code, B: m.type, C: m.brand, D: m.color, E: m.kg, F: m.supplier, J: m.minStock };
    for (const [col, v] of Object.entries(cells)) if (v !== "" && v != null && !(typeof v === "number" && !isFinite(v))) stage("Materiais", col + r, v, null, checks, desc, col + (I.matTplRow || I.matLastRow), undefined, "material");
  });
  const news = DATA.purchases.filter(p => p.isNew); if (!news.length) return;
  const base = I.comLastRow + 1, from = c => c + I.comLastRow, prot = new Set((DATA.protectedCols || {}).Compras || ["C", "G"]);
  news.forEach((p, k) => {
    const r = base + k, desc = `Compra ${p.code} (${fmtDate(p.date)})`;
    const checks = [{ ref: "B" + r, expect: "" }];
    // artigos que não são filamento: a descrição vai para as Notas (a coluna do nome do artigo é calculada)
    const notes = p.other && p.desc ? (p.desc + (p.notes ? " · " + p.notes : "")) : p.notes;
    const cells = { A: p.date, B: p.code, D: p.supplier, E: p.qty, F: p.price, H: notes, I: p.payer };
    for (const [col, v] of Object.entries(cells)) if (v !== "" && v != null && !prot.has(col)) stage("Compras", col + r, v, null, checks, desc, from(col), undefined, "compra");
  });
}
// pode acrescentar mais uma compra sem tocar na linha do total?
function purchaseRoom() {
  const I = DATA.stockInfo, next = I.comLastRow + 1 + DATA.purchases.filter(p => p.isNew).length;
  if (I.comTotalRow && next >= I.comTotalRow) return `Na aba Compras, a linha do TOTAL (linha ${I.comTotalRow}) está logo a seguir às compras. A app não escreve nas células pretas, por isso não a pode mover. No Excel, insiram linhas vazias acima do total (com as fórmulas das colunas C e G arrastadas para baixo) e voltem a ler o Excel na app.`;
  if (next > 500) return "A aba Compras chegou à linha 500.";
  return "";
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
    const c = lineCost(o, s);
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
  const tests = DATA.tests.filter(t => t.kind !== "interna").map(t => ({ ...t, d: serialDate(t.date), cost: pieceCost(t.code, t.grams, parseHours(t.hoursText), 0, s0).total }));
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
  const mv = M.movements || [], isTransfer = x => normH(x.type).startsWith("transfer"), isWithdraw = x => normH(x.type).startsWith("distribui");
  const recvBy = name => live.filter(l => l.o.paid === "Sim" && l.o.recv === name), passedBy = name => recvBy(name).filter(l => l.o.passed === "Sim");
  const paidBy = name => sum(DATA.purchases.filter(x => x.payer === name), x => x.total) + sum(invest.filter(x => !x.dup && x.payer === name), x => x.value) + sum(expenses.filter(x => !x.dup && x.payer === name), x => x.value);
  const partners = M.partners.map(p => {
    const fil = sum(DATA.purchases.filter(x => x.payer === p.name), x => x.total);
    const eq = sum(invest.filter(x => !x.dup && x.payer === p.name), x => x.value);
    const other = sum(expenses.filter(x => !x.dup && x.payer === p.name), x => x.value);
    const got = sum(recvBy(p.name), l => l.rev);
    // deu: transferências e levantamentos que saíram dele + dinheiro de clientes que passou para a conta do negócio
    const gave = sum(mv.filter(x => x.from === p.name), x => x.value) + sum(passedBy(p.name), l => l.rev);
    const took = sum(mv.filter(x => x.to === p.name), x => x.value);
    return { ...p, fil, eq, other, paid: fil + eq + other, got, gave, took, net: fil + eq + other - got + gave - took };
  });
  // quem tem o dinheiro do negócio neste momento (sócios + conta do negócio)
  const holders = [...M.partners.map(p => p.name), ...(M.account ? [M.account] : [])].map(name => {
    const rec = sum(recvBy(name), l => l.rev), out = paidBy(name);
    let tr = sum(mv.filter(x => isTransfer(x) && x.to === name), x => x.value) - sum(mv.filter(x => isTransfer(x) && x.from === name), x => x.value) - sum(passedBy(name), l => l.rev);
    if (name === M.account) tr += sum(live.filter(l => l.o.paid === "Sim" && l.o.passed === "Sim"), l => l.rev);
    const wd = sum(mv.filter(x => isWithdraw(x) && x.from === name), x => x.value);
    return { name, rec, out, tr, wd, hand: rec - out + tr - wd, isAccount: name === M.account };
  });
  const toPass = live.filter(l => l.o.paid === "Sim" && l.o.recv && l.o.recv !== M.account && l.o.passed !== "Sim" && DATA.enc.passed);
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
  return { holders, toPass, lines, orders, partners, netTotal, noPayer, noRecv, months, notes, investTotal, net, gross, fixedAll, testsAll, yearRev,
    soldRev: sum(sold, l => l.rev), soldProfit: sum(sold, l => l.profit), unpaid: sum(orders, o => o.unpaid), tests, invest };
}

function groupedProducts() {
  const out = []; let last = null;
  for (const p of DATA.products) {
    const h = parseHours(p.hoursText);
    const pf = (p.fils || [{ code: p.code, grams: p.grams }]).filter(f => f.code || f.grams);
    // formato antigo (uma cor por linha): linhas seguidas com o mesmo nome são o mesmo produto.
    // formato novo (até 4 cores por linha): cada linha é um produto; nomes repetidos são variantes de cor
    const multiCols = DATA.proCols && DATA.proCols.fils.length > 1;
    if (!multiCols && last && last.name === p.name && last.lastRow === p.row - 1) { last.fils.push(...pf); last.hours = Math.max(last.hours, h); last.lastRow = p.row; continue; }
    // "Quantidade" na aba Produtos = peças por prato; peso e horas são do prato inteiro
    last = { name: p.name, fils: pf.length ? pf : [{ code: p.code, grams: p.grams }], hours: h, units: Math.max(1, Math.round(p.qty) || 1), size: p.size, lastRow: p.row }; out.push(last);
  }
  // nomes repetidos: junta as cores ao nome para se distinguirem na lista
  const count = {}; for (const p of out) count[p.name] = (count[p.name] || 0) + 1;
  for (const p of out) if (count[p.name] > 1) p.label = `${p.name} (${p.fils.map(f => f.code).filter(Boolean).join(" + ")})`;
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
