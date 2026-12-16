// =====================================================================
// ZIP / XLSX: leitura e escrita sem bibliotecas externas
// =====================================================================
async function inflateRaw(bytes) {
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}
async function deflateRaw(bytes) {
  const stream = new Blob([bytes]).stream().pipeThrough(new CompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}
const CRC_TABLE = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(u8) { let c = 0xFFFFFFFF; for (let i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }

function unzip(buf) {
  const dv = new DataView(buf), u8 = new Uint8Array(buf), entries = [];
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) { if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; } }
  if (eocd < 0) throw new Error("O ficheiro não parece ser um .xlsx válido.");
  const count = dv.getUint16(eocd + 10, true); let p = dv.getUint32(eocd + 16, true);
  const td = new TextDecoder();
  for (let n = 0; n < count; n++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error("Estrutura do ficheiro inesperada.");
    const flags = dv.getUint16(p + 8, true), method = dv.getUint16(p + 10, true), time = dv.getUint16(p + 12, true), date = dv.getUint16(p + 14, true);
    const crc = dv.getUint32(p + 16, true), csize = dv.getUint32(p + 20, true), usize = dv.getUint32(p + 24, true);
    const nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
    const lho = dv.getUint32(p + 42, true), nameBytes = u8.slice(p + 46, p + 46 + nlen);
    const start = lho + 30 + dv.getUint16(lho + 26, true) + dv.getUint16(lho + 28, true);
    entries.push({ name: td.decode(nameBytes), nameBytes, flags, method, time, date, crc, csize, usize, data: u8.subarray(start, start + csize) });
    p += 46 + nlen + xlen + clen;
  }
  const byName = Object.fromEntries(entries.map(e => [e.name, e]));
  return {
    entries,
    async text(name) { const e = byName[name]; if (!e) return null; return new TextDecoder("utf-8").decode(e.method === 0 ? e.data : await inflateRaw(e.data)); }
  };
}
async function zipRebuild(zip, replaced /* {name: string xml} */) {
  const enc = new TextEncoder(), parts = [], central = [];
  let offset = 0;
  for (const e of zip.entries) {
    let { method, crc, csize, usize, data } = e;
    if (replaced[e.name] != null) {
      const raw = enc.encode(replaced[e.name]);
      data = await deflateRaw(raw); method = 8; crc = crc32(raw); csize = data.length; usize = raw.length;
    }
    const flags = e.flags & 0x0800; // mantém só a flag UTF-8; tamanhos vão no cabeçalho
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, flags, true); lh.setUint16(8, method, true);
    lh.setUint16(10, e.time, true); lh.setUint16(12, e.date, true); lh.setUint32(14, crc, true); lh.setUint32(18, csize, true);
    lh.setUint32(22, usize, true); lh.setUint16(26, e.nameBytes.length, true); lh.setUint16(28, 0, true);
    parts.push(new Uint8Array(lh.buffer), e.nameBytes, data);
    const ch = new DataView(new ArrayBuffer(46));
    ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, flags, true);
    ch.setUint16(10, method, true); ch.setUint16(12, e.time, true); ch.setUint16(14, e.date, true); ch.setUint32(16, crc, true);
    ch.setUint32(20, csize, true); ch.setUint32(24, usize, true); ch.setUint16(28, e.nameBytes.length, true);
    ch.setUint32(42, offset, true);
    central.push(new Uint8Array(ch.buffer), e.nameBytes);
    offset += 30 + e.nameBytes.length + data.length;
  }
  const cdSize = central.reduce((a, b) => a + b.length, 0);
  const eocd = new DataView(new ArrayBuffer(22));
  eocd.setUint32(0, 0x06054b50, true); eocd.setUint16(8, zip.entries.length, true); eocd.setUint16(10, zip.entries.length, true);
  eocd.setUint32(12, cdSize, true); eocd.setUint32(16, offset, true);
  return await new Blob([...parts, ...central, new Uint8Array(eocd.buffer)]).arrayBuffer();
}

const parseXml = s => new DOMParser().parseFromString(s, "application/xml");
const splitRef = ref => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return [m[1], +m[2]]; };
const colNum = c => { let n = 0; for (const ch of c) n = n * 26 + ch.charCodeAt(0) - 64; return n; };

async function openWorkbook(buf) {
  const zip = unzip(buf);
  const wb = parseXml(await zip.text("xl/workbook.xml")), rels = parseXml(await zip.text("xl/_rels/workbook.xml.rels"));
  const relMap = {}; for (const r of rels.getElementsByTagName("Relationship")) relMap[r.getAttribute("Id")] = r.getAttribute("Target");
  const ssText = await zip.text("xl/sharedStrings.xml"), shared = [];
  if (ssText) for (const si of parseXml(ssText).getElementsByTagName("si")) { let t = ""; for (const tn of si.getElementsByTagName("t")) t += tn.textContent; shared.push(t); }
  const paths = {};
  for (const s of wb.getElementsByTagName("sheet")) {
    const rid = s.getAttribute("r:id") || s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
    const target = relMap[rid]; if (!target) continue;
    paths[s.getAttribute("name").normalize("NFC").toLowerCase()] = target.startsWith("/") ? target.slice(1) : "xl/" + target;
  }
  // abas gigantes (ex.: fórmulas arrastadas até à linha 1 048 576) rebentam a memória: avisa antes de tentar ler
  const LIMIT = 40 * 1024 * 1024;
  for (const s of wb.getElementsByTagName("sheet")) {
    const pth = paths[s.getAttribute("name").normalize("NFC").toLowerCase()], e = zip.entries.find(x => x.name === pth);
    if (e && e.usize > LIMIT) {
      const err = new Error(`A aba "${s.getAttribute("name")}" está enorme (${Math.round(e.usize / 1048576)} MB por dentro). Normalmente é porque há fórmulas ou formatação arrastadas até ao fim da folha (linha 1 048 576). No Excel, apague as linhas vazias a seguir aos dados nessa aba (selecione a primeira linha vazia, Ctrl+Shift+Seta para baixo, botão direito → Eliminar), grave e volte a abrir na app.`);
      err.bigSheet = true; throw err;
    }
  }
  // cores de fundo das células (styles.xml): serve para saber que colunas são "pretas" (calculadas, proibidas à app)
  const xfFill = [], fillBlack = [];
  const stText = await zip.text("xl/styles.xml");
  if (stText) {
    const st = parseXml(stText), fillsEl = st.getElementsByTagName("fills")[0], xfsEl = st.getElementsByTagName("cellXfs")[0];
    if (fillsEl) for (const f of fillsEl.getElementsByTagName("fill")) {
      const pf = f.getElementsByTagName("patternFill")[0], fg = pf && pf.getElementsByTagName("fgColor")[0];
      let black = false;
      if (pf && pf.getAttribute("patternType") === "solid" && fg) {
        const rgb = (fg.getAttribute("rgb") || "").toUpperCase(), theme = fg.getAttribute("theme"), tint = parseFloat(fg.getAttribute("tint") || "0");
        if (rgb) { const a = rgb.length === 8 ? parseInt(rgb.slice(0, 2), 16) : 255, h = rgb.slice(-6); const r = parseInt(h.slice(0, 2), 16), g = parseInt(h.slice(2, 4), 16), b = parseInt(h.slice(4, 6), 16);
          black = a > 0 && (0.2126 * r + 0.7152 * g + 0.0722 * b) < 60; }
        else if (theme === "1" || theme === "3") black = tint < 0.35;   // escuro 1 / escuro 2 do tema
      }
      fillBlack.push(black);
    }
    if (xfsEl) for (const x of xfsEl.getElementsByTagName("xf")) xfFill.push(+(x.getAttribute("fillId") || 0));
  }
  const isBlackStyle = sIdx => sIdx != null && !!fillBlack[xfFill[sIdx]];
  const cache = {};
  async function sheet(name) {
    const path = paths[name.toLowerCase()]; if (!path) return null;
    if (cache[path]) return cache[path];
    const doc = parseXml(await zip.text(path)), cells = {}, formulas = new Set(), ftext = {}, black = new Set();
    for (const c of doc.getElementsByTagName("c")) {
      const ref = c.getAttribute("r"), t = c.getAttribute("t"), v = c.getElementsByTagName("v")[0];
      const fEl = c.getElementsByTagName("f")[0]; if (fEl) { formulas.add(ref); ftext[ref] = fEl.textContent || ""; }
      if (c.hasAttribute("s") && isBlackStyle(+c.getAttribute("s"))) black.add(ref);
      let val = null;
      if (t === "s") val = v ? shared[+v.textContent] : null;
      else if (t === "inlineStr") { let s = ""; for (const tn of c.getElementsByTagName("t")) s += tn.textContent; val = s; }
      else if (t === "str" || t === "e") val = v ? v.textContent : null;
      else if (t === "b") val = v ? v.textContent === "1" : null;
      else val = v ? parseFloat(v.textContent) : null;
      if (val !== null && val !== "") cells[ref] = val;
    }
    // protegida = célula a preto, ou coluna cujo cabeçalho (linha 1) é preto, ou o próprio cabeçalho de uma coluna preta
    const isProtected = ref => { if (black.has(ref)) return true; const [col] = splitRef(ref); return black.has(col + "1"); };
    return (cache[path] = { cells, formulas, ftext, black, get: r => cells[r], isFormula: r => formulas.has(r), formulaText: r => ftext[r] || "", isProtected });
  }
  return { zip, paths, sheet, wbText: () => zip.text("xl/workbook.xml") };
}

// escreve valores (não fórmulas) nas células indicadas; devolve o novo ficheiro
async function writeChanges(buf, changes) {
  const wb = await openWorkbook(buf), replaced = {}, bySheet = {};
  for (const ch of changes) (bySheet[ch.sheet] ||= []).push(ch);
  for (const [sheetName, list] of Object.entries(bySheet)) {
    const path = wb.paths[sheetName.toLowerCase()]; if (!path) throw new Error(`Aba ${sheetName} não existe.`);
    const doc = parseXml(await wb.zip.text(path));
    if (doc.getElementsByTagName("parsererror").length) throw new Error(`Não consegui ler a aba ${sheetName}.`);
    for (const ch of list) setCellXml(doc, ch.ref, ch.value, ch.styleFrom, ch.opts || {});
    replaced[path] = serialize(doc);
  }
  const wdoc = parseXml(await wb.wbText()), NS = wdoc.documentElement.namespaceURI;
  let cp = wdoc.getElementsByTagNameNS(NS, "calcPr")[0];
  if (!cp) { cp = wdoc.createElementNS(NS, "calcPr"); const after = wdoc.getElementsByTagNameNS(NS, "definedNames")[0] || wdoc.getElementsByTagNameNS(NS, "sheets")[0]; after.parentNode.insertBefore(cp, after.nextSibling); }
  cp.setAttribute("fullCalcOnLoad", "1");   // o Excel recalcula tudo ao abrir
  replaced["xl/workbook.xml"] = serialize(wdoc);
  return zipRebuild(wb.zip, replaced);
}
function serialize(doc) {
  const s = new XMLSerializer().serializeToString(doc);
  return s.startsWith("<?xml") ? s : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + s;
}
// opts.formula: escreve uma fórmula (sem "="); opts.replaceFormula: pode substituir uma fórmula existente;
// opts.forceStyle: copia o estilo de styleFrom mesmo que a célula já exista
function setCellXml(doc, ref, value, styleFrom, opts = {}) {
  const NS = doc.documentElement.namespaceURI, sd = doc.getElementsByTagNameNS(NS, "sheetData")[0];
  const [col, rowN] = splitRef(ref);
  let rowEl = null, beforeRow = null;
  for (const r of sd.children) { const n = +r.getAttribute("r"); if (n === rowN) { rowEl = r; break; } if (n > rowN) { beforeRow = r; break; } }
  if (!rowEl) { rowEl = doc.createElementNS(NS, "row"); rowEl.setAttribute("r", rowN); sd.insertBefore(rowEl, beforeRow); }
  let c = null, beforeC = null;
  for (const x of rowEl.children) {
    if (x.localName !== "c") continue;
    const xr = x.getAttribute("r"); if (xr === ref) { c = x; break; }
    if (xr && colNum(splitRef(xr)[0]) > colNum(col)) { beforeC = x; break; }
  }
  const copyStyle = () => { if (!styleFrom) return; for (const x of doc.getElementsByTagNameNS(NS, "c")) if (x.getAttribute("r") === styleFrom) { const s = x.getAttribute("s"); if (s) c.setAttribute("s", s); else c.removeAttribute("s"); break; } };
  if (!c) {
    c = doc.createElementNS(NS, "c"); c.setAttribute("r", ref);
    copyStyle();
    rowEl.insertBefore(c, beforeC); rowEl.removeAttribute("spans");
  } else if (opts.forceStyle) copyStyle();
  if (c.getElementsByTagNameNS(NS, "f").length && !opts.replaceFormula) throw new Error(`A célula ${ref} tem uma fórmula e não pode ser escrita pela app.`);
  while (c.firstChild) c.removeChild(c.firstChild);
  c.removeAttribute("t");
  if (opts.formula) { const f = doc.createElementNS(NS, "f"); f.textContent = opts.formula; c.appendChild(f); }
  else if (value == null || value === "") return;
  else if (typeof value === "number") { const v = doc.createElementNS(NS, "v"); v.textContent = String(value); c.appendChild(v); }
  else { c.setAttribute("t", "inlineStr"); const is = doc.createElementNS(NS, "is"), t = doc.createElementNS(NS, "t"); t.textContent = String(value); is.appendChild(t); c.appendChild(is); }
  const dim = doc.getElementsByTagNameNS(NS, "dimension")[0];
  if (dim) { const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(dim.getAttribute("ref") || "");
    if (m) { const c2 = colNum(col) > colNum(m[3]) ? col : m[3], r2 = Math.max(rowN, +m[4]); dim.setAttribute("ref", `${m[1]}${m[2]}:${c2}${r2}`); } }
}
