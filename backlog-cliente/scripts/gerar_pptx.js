#!/usr/bin/env node
/*
 * Gera a apresentação de backlog (.pptx) a partir de um backlog.json.
 * Uso: node gerar_pptx.js caminho/backlog.json [saida.pptx]
 *
 * Cada slide de item recebe uma "pílula" de status com objectName "status|<id>",
 * para que o sincronizar (backlog.py sincronizar) consiga ler de volta
 * alterações feitas à mão no PowerPoint.
 */
const fs = require("fs");
const path = require("path");
const SKILL_DIR = path.dirname(__dirname);

let PptxGenJS;
try {
  PptxGenJS = require("pptxgenjs");
} catch (e) {
  console.error("pptxgenjs não encontrado. Rode: npm install --prefix " + __dirname);
  process.exit(2);
}

const STATUS = JSON.parse(fs.readFileSync(path.join(__dirname, "status.json"), "utf8"));
const ORDEM_STATUS = ["informacao", "a_fazer", "aguardando", "apresentar", "validar", "concluido"];

// ---------- paleta / grid ----------
const W = 13.333, H = 7.5, MX = 0.6;
const C = {
  bg: "0E0E10", card: "1A1A1F", card2: "24242B", line: "34343C",
  text: "FFFFFF", muted: "A1A1AA", dim: "6B6B74",
};
const FONT_H = "Arial", FONT_B = "Arial";

// ---------- util ----------
const arg = process.argv.slice(2);
if (!arg[0]) { console.error("Uso: node gerar_pptx.js backlog.json [saida.pptx]"); process.exit(1); }
const jsonPath = path.resolve(arg[0]);
const baseDir = path.dirname(jsonPath);
const B = JSON.parse(fs.readFileSync(jsonPath, "utf8"));
const CLI = B.cliente || {};
const ACC = (CLI.cor || "FF7A1A").replace("#", "").toUpperCase();
const AGENCIA = (B.agencia && B.agencia.nome) || "VISKOO";
// logo da agência: agencia.logo (null = só texto); padrão = assets/agencia-logo.png da skill
const AG_LOGO = B.agencia && B.agencia.logo === null ? null
  : resolverImg((B.agencia && B.agencia.logo) || "assets/agencia-logo.png");
const AG_ICONE = resolverImg(B.agencia && B.agencia.icone);
const CLI_LOGO = resolverImg(CLI.logo);

const TIPOS_BACKLOG = { marketing: "Marketing", site: "Site", weeks: "WEEKS" };
const TIPO_ITEM = {
  tarefa: "Tarefa", informacao: "Informação", roteiro: "Roteiro", narrativa: "Narrativa",
  link: "Link", ajuste_site: "Ajuste de site", metricas: "Métricas", lista: "Lista", reuniao: "Reunião",
};

function nomeArquivo() {
  const t = TIPOS_BACKLOG[CLI.tipo] || "Backlog";
  const cod = CLI.codigo ? CLI.codigo + "-" : "";
  return `${cod}${CLI.nome || "Cliente"} [Backlog] ${t}.pptx`;
}
const outPath = arg[1] ? path.resolve(arg[1]) : path.join(baseDir, nomeArquivo());

function st(s) { return STATUS[s] || STATUS.informacao; }
function lum(hex) {
  const n = parseInt(hex, 16), r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
  return (0.299 * r + 0.587 * g + 0.114 * b) / 255;
}
function textOn(hex) { return lum(hex) > 0.6 ? "111114" : "FFFFFF"; }
function fmtData(d) {
  if (!d) return "";
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(d);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : d;
}
function asArr(x) { return Array.isArray(x) ? x : x ? [x] : []; }

// Resolve caminho de imagem: absoluto, relativo à pasta do cliente ou à pasta da skill.
function resolverImg(rel) {
  if (!rel) return null;
  for (const p of [rel, path.join(baseDir, rel), path.join(SKILL_DIR, rel)]) {
    if (path.isAbsolute(p) && fs.existsSync(p)) return p;
  }
  return null;
}
// Dimensões em pixels de PNG/JPEG/GIF (sem dependências).
function imgSize(p) {
  try {
    const b = fs.readFileSync(p);
    if (b.readUInt32BE(0) === 0x89504e47) return [b.readUInt32BE(16), b.readUInt32BE(20)];
    if (b.toString("ascii", 0, 3) === "GIF") return [b.readUInt16LE(6), b.readUInt16LE(8)];
    if (b[0] === 0xff && b[1] === 0xd8) {
      let i = 2;
      while (i < b.length) {
        if (b[i] !== 0xff) { i++; continue; }
        const m = b[i + 1], len = b.readUInt16BE(i + 2);
        if (m >= 0xc0 && m <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(m)) return [b.readUInt16BE(i + 7), b.readUInt16BE(i + 5)];
        i += 2 + len;
      }
    }
  } catch (e) { /* ignora */ }
  return [1, 1];
}
// Coloca a imagem inteira (contain) e centralizada dentro da caixa.
function addImgContain(s, p, x, y, w, h, align = "center") {
  const [iw, ih] = imgSize(p);
  const r = Math.min(w / iw, h / ih), ww = iw * r, hh = ih * r;
  const xx = align === "right" ? x + w - ww : align === "left" ? x : x + (w - ww) / 2;
  s.addImage({ path: p, x: xx, y: y + (h - hh) / 2, w: ww, h: hh });
}

// Estima um tamanho de fonte que caiba na caixa (w,h em polegadas).
function fit(text, w, h, max, min, lineH = 1.25) {
  const paras = String(text || "").split("\n");
  for (let pt = max; pt >= min; pt -= 1) {
    const cw = (pt / 72) * 0.52;               // largura média do caractere (Arial)
    const perLine = Math.max(1, Math.floor((w - 0.15) / cw));
    let lines = 0;
    for (const p of paras) lines += Math.max(1, Math.ceil(p.length / perLine));
    if (lines * (pt / 72) * lineH + 0.1 <= h) return pt;
  }
  return min;
}
function allItems() {
  const out = [];
  for (const s of B.secoes || []) for (const it of s.itens || []) out.push({ ...it, _secao: s });
  return out;
}
function contar(items) {
  const c = {}; ORDEM_STATUS.forEach(k => (c[k] = 0));
  items.forEach(i => { c[i.status] = (c[i.status] || 0) + 1; });
  return c;
}
function progresso(items) {
  const acion = items.filter(i => i.status !== "informacao");
  if (!acion.length) return 0;
  return Math.round((100 * acion.filter(i => i.status === "concluido").length) / acion.length);
}

// ---------- apresentação ----------
const pres = new PptxGenJS();
pres.layout = "LAYOUT_WIDE";
pres.title = `Backlog ${CLI.nome || ""}`;
pres.author = AGENCIA;
pres.company = AGENCIA.replace(/&/g, "&amp;");
pres.theme = { headFontFace: FONT_H, bodyFontFace: FONT_B };

pres.defineSlideMaster({
  title: "VK_DARK",
  background: { color: C.bg },
  objects: [],
  slideNumber: { x: W - MX - 0.6, y: H - 0.5, w: 0.6, h: 0.3, fontFace: FONT_B, fontSize: 10, color: C.dim, align: "right" },
});

let secaoAtual = null;
function novoSlide(kind, id) {
  const s = pres.addSlide({ masterName: "VK_DARK", sectionTitle: secaoAtual || undefined });
  if (AG_LOGO) addImgContain(s, AG_LOGO, W - MX - 2.0, 0.33, 2.0, 0.3, "right");
  else s.addText(AGENCIA, {
    x: W - MX - 2.2, y: 0.3, w: 2.2, h: 0.4, isTextBox: true, margin: 0,
    fontFace: FONT_H, fontSize: 15, bold: true, charSpacing: 4, color: C.text, align: "right",
  });
  const rodape = [CLI.codigo, CLI.nome].filter(Boolean).join(" · ");
  s.addText(rodape, {
    x: W / 2 - 3, y: H - 0.5, w: 6, h: 0.3, isTextBox: true, margin: 0,
    fontSize: 10, color: C.dim, align: "center",
    objectName: `vk-slide|${kind}|${id || ""}`,
  });
  return s;
}
function secao(titulo) { pres.addSection({ title: titulo }); secaoAtual = titulo; }

function eyebrow(s, text, color = C.muted) {
  s.addText(String(text || "").toUpperCase(), {
    x: MX, y: 0.32, w: 9, h: 0.35, isTextBox: true, margin: 0,
    fontSize: 11, bold: true, charSpacing: 2, color,
  });
}
function titulo(s, text, opts = {}) {
  const x0 = opts.x || MX;
  const w = opts.w || W - x0 - MX - 2.4;
  const size = fit(text, w, 0.95, opts.max || 30, 20, 1.1);
  s.addText(text, {
    x: x0, y: opts.y || 0.72, w, h: 0.95, isTextBox: true, margin: 0, valign: "top",
    fontFace: FONT_H, fontSize: size, bold: true, color: C.text,
  });
}
function pilula(s, status, id) {
  const o = st(status);
  s.addText(o.rotulo, {
    shape: pres.ShapeType.roundRect, rectRadius: 0.19,
    x: MX, y: H - 0.66, w: 1.9, h: 0.38, margin: 0, align: "center", valign: "middle",
    fill: { color: o.cor }, fontSize: 12, bold: true, color: textOn(o.cor),
    objectName: `status|${id}`,
  });
}
function metaRodape(s, it) {
  const partes = [it.id];
  if (it.responsavel) partes.push(it.responsavel);
  if (it.prazo) partes.push("prazo " + fmtData(it.prazo));
  else if (it.atualizado_em) partes.push("atualizado " + fmtData(it.atualizado_em));
  const t = partes.join("  ·  ");
  s.addText(t, {
    x: MX + 2.1, y: H - 0.62, w: 3.0, h: 0.3, isTextBox: true, margin: 0,
    fontSize: fit(t, 3.0, 0.3, 11, 8, 1.0), color: it.prazo ? C.muted : C.dim, valign: "middle",
  });
}
function dot(s, x, y, d, color) {
  s.addShape(pres.ShapeType.ellipse, { x, y, w: d, h: d, fill: { color }, line: { color, width: 0 } });
}
function card(s, x, y, w, h, color = C.card) {
  s.addShape(pres.ShapeType.roundRect, { x, y, w, h, rectRadius: 0.12, fill: { color }, line: { color, width: 0 } });
}
function seta(s, x1, y, x2, color = C.dim) {
  s.addShape(pres.ShapeType.line, { x: x1, y, w: x2 - x1, h: 0, line: { color, width: 2, endArrowType: "triangle" } });
}
function corpoTexto(it) {
  const parts = [];
  if (it.descricao) parts.push({ t: it.descricao, b: false });
  for (const b of asArr(it.itens)) parts.push({ t: typeof b === "string" ? b : b.texto, b: true });
  return parts;
}
function addCorpo(s, parts, x, y, w, h, max = 18) {
  if (!parts.length) return;
  const plano = parts.map(p => p.t).join("\n");
  const size = fit(plano, w - (parts.some(p => p.b) ? 0.3 : 0), h, max, 11, 1.35);
  const runs = parts.map((p, i) => ({
    text: p.t,
    options: {
      bullet: p.b ? { indent: 18 } : false, breakLine: i < parts.length - 1,
      paraSpaceAfter: 6, color: p.b ? C.text : "D4D4D8",
    },
  }));
  s.addText(runs, { x, y, w, h, isTextBox: true, margin: 0, valign: "top", fontSize: size, color: C.text });
}
function imagem(s, rel, x, y, w, h) {
  if (!rel) return false;
  const p = path.isAbsolute(rel) ? rel : path.join(baseDir, rel);
  if (!fs.existsSync(p)) return false;
  card(s, x, y, w, h, C.card);
  addImgContain(s, p, x + 0.15, y + 0.15, w - 0.3, h - 0.3);
  return true;
}

// ---------- slides fixos ----------
// Tela 1: logo do cliente (fundo em cliente.logo_fundo; padrão branco)
function slideLogoCliente() {
  const fundo = (CLI.logo_fundo || (CLI_LOGO ? "FFFFFF" : C.bg)).replace("#", "");
  const s = pres.addSlide({ sectionTitle: secaoAtual || undefined });
  s.background = { color: fundo };
  if (CLI_LOGO) addImgContain(s, CLI_LOGO, W / 2 - 3.5, H / 2 - 1.6, 7, 3.2);
  else s.addText(CLI.nome || "Cliente", {
    x: MX, y: H / 2 - 0.8, w: W - 2 * MX, h: 1.6, isTextBox: true, margin: 0, align: "center", valign: "middle",
    fontFace: FONT_H, fontSize: fit(CLI.nome, W - 2 * MX, 1.6, 66, 36, 1.05), bold: true, color: textOn(fundo),
  });
  s.addText("", { x: 0, y: H - 0.1, w: 0.1, h: 0.1, isTextBox: true, margin: 0, objectName: "vk-slide|logo-cliente|" });
}
// Tela 2: ícone + logo da agência
function slideLogoAgencia() {
  const s = pres.addSlide({ sectionTitle: secaoAtual || undefined });
  s.background = { color: C.bg };
  if (AG_ICONE) addImgContain(s, AG_ICONE, W / 2 - 1.1, 1.55, 2.2, 2.2);
  const y = AG_ICONE ? 4.15 : H / 2 - 0.55;
  if (AG_LOGO) addImgContain(s, AG_LOGO, W / 2 - 3, y, 6, 1.1);
  else s.addText(AGENCIA, { x: MX, y, w: W - 2 * MX, h: 1.1, isTextBox: true, margin: 0, align: "center", valign: "middle", fontSize: 54, bold: true, charSpacing: 8, color: C.text });
  s.addText("", { x: 0, y: H - 0.1, w: 0.1, h: 0.1, isTextBox: true, margin: 0, objectName: "vk-slide|logo-agencia|" });
}

function slideCapa() {
  const s = novoSlide("capa");
  const cods = ORDEM_STATUS.map(k => STATUS[k].cor);
  cods.forEach((c, i) => dot(s, MX + i * 0.42, 1.25, 0.26, c));
  s.addText("BACKLOG · " + (TIPOS_BACKLOG[CLI.tipo] || "").toUpperCase(), {
    x: MX, y: 1.85, w: 9, h: 0.4, isTextBox: true, margin: 0, fontSize: 14, bold: true, charSpacing: 3, color: ACC,
  });
  s.addText(CLI.nome || "Cliente", {
    x: MX, y: 2.3, w: 11.5, h: 1.5, isTextBox: true, margin: 0, valign: "top",
    fontFace: FONT_H, fontSize: fit(CLI.nome, 11.5, 1.5, 60, 36, 1.05), bold: true, color: C.text,
  });
  const linhas = [
    CLI.segmento && ["Segmento", CLI.segmento],
    CLI.oferta && ["Oferta principal", CLI.oferta],
    CLI.inicio && ["Início", fmtData(CLI.inicio)],
    CLI.responsavel && ["Responsável", CLI.responsavel],
  ].filter(Boolean);
  linhas.forEach(([k, v], i) => {
    const y = 4.25 + i * 0.5;
    s.addText(k.toUpperCase(), { x: MX, y, w: 2.4, h: 0.4, isTextBox: true, margin: 0, fontSize: 11, bold: true, charSpacing: 1, color: C.dim, valign: "middle" });
    s.addText(v, { x: MX + 2.4, y, w: 8.5, h: 0.4, isTextBox: true, margin: 0, fontSize: fit(v, 8.5, 0.4, 16, 11), color: C.text, valign: "middle" });
  });
  if (CLI.codigo) {
    s.addText(CLI.codigo, { x: W - MX - 3, y: H - 1.6, w: 3, h: 0.9, isTextBox: true, margin: 0, fontSize: 54, bold: true, color: C.card2, align: "right" });
  }
}

function slideLegenda() {
  const s = novoSlide("legenda");
  eyebrow(s, "Como ler este backlog");
  titulo(s, "Legenda de status");
  const n = ORDEM_STATUS.length, gw = (W - 2 * MX) / n;
  ORDEM_STATUS.forEach((k, i) => {
    const o = STATUS[k], cx = MX + i * gw + gw / 2;
    dot(s, cx - 0.45, 2.3, 0.9, o.cor);
    s.addText(o.rotulo, { x: cx - gw / 2 + 0.1, y: 3.45, w: gw - 0.2, h: 0.45, isTextBox: true, margin: 0, align: "center", fontSize: 17, bold: true, color: C.text });
    s.addText(o.significado, { x: cx - gw / 2 + 0.15, y: 3.95, w: gw - 0.3, h: 1.2, isTextBox: true, margin: 0, align: "center", valign: "top", fontSize: 13, color: C.muted });
  });
  s.addText("Cada slide de item traz a pílula de status no canto inferior esquerdo. Para atualizar à mão no PowerPoint, troque o texto da pílula por um dos rótulos acima.", {
    x: MX, y: 5.6, w: W - 2 * MX, h: 0.7, isTextBox: true, margin: 0, fontSize: 12, color: C.dim, italic: true,
  });
}

function slidePainel() {
  const s = novoSlide("painel");
  const items = allItems();
  const c = contar(items), pct = progresso(items);
  eyebrow(s, "Painel de andamento" + (B.atualizado_em ? " · " + fmtData(B.atualizado_em) : ""));
  titulo(s, "Onde o projeto está hoje");
  // número grande
  s.addText(pct + "%", { x: MX, y: 2.0, w: 3.6, h: 1.4, isTextBox: true, margin: 0, fontSize: 80, bold: true, color: ACC });
  s.addText("das tarefas concluídas", { x: MX, y: 3.4, w: 3.6, h: 0.4, isTextBox: true, margin: 0, fontSize: 15, color: C.muted });
  ORDEM_STATUS.forEach((k, i) => {
    const y = 4.1 + i * 0.38;
    dot(s, MX, y + 0.08, 0.2, STATUS[k].cor);
    s.addText(STATUS[k].rotulo, { x: MX + 0.35, y, w: 2.3, h: 0.36, isTextBox: true, margin: 0, fontSize: 13, color: C.text, valign: "middle" });
    s.addText(String(c[k] || 0), { x: MX + 2.6, y, w: 0.8, h: 0.36, isTextBox: true, margin: 0, fontSize: 13, bold: true, color: C.text, align: "right", valign: "middle" });
  });
  // barras por seção
  const secs = (B.secoes || []).slice(0, 9);
  const bx = 5.0, bw = W - MX - bx, top = 2.0;
  const rowH = Math.min(0.55, 4.4 / Math.max(1, secs.length));
  secs.forEach((sec, i) => {
    const y = top + i * rowH, its = sec.itens || [];
    s.addText(sec.titulo, { x: bx, y, w: bw - 1.0, h: rowH * 0.5, isTextBox: true, margin: 0, fontSize: 12, color: C.text, valign: "bottom" });
    s.addText(`${its.filter(x => x.status === "concluido").length}/${its.length}`, { x: W - MX - 1.0, y, w: 1.0, h: rowH * 0.5, isTextBox: true, margin: 0, fontSize: 11, color: C.muted, align: "right", valign: "bottom" });
    const by = y + rowH * 0.55, bh = Math.min(0.16, rowH * 0.3);
    s.addShape(pres.ShapeType.rect, { x: bx, y: by, w: bw, h: bh, fill: { color: C.card2 }, line: { color: C.card2, width: 0 } });
    if (its.length) {
      let x = bx; const cc = contar(its);
      ORDEM_STATUS.slice().reverse().forEach(k => {
        const ww = (bw * (cc[k] || 0)) / its.length;
        if (ww > 0.001) {
          s.addShape(pres.ShapeType.rect, { x, y: by, w: ww, h: bh, fill: { color: STATUS[k].cor }, line: { color: STATUS[k].cor, width: 0 } });
          x += ww;
        }
      });
    }
  });
  if ((B.secoes || []).length > 9) {
    s.addText(`+ ${(B.secoes || []).length - 9} seções`, { x: bx, y: top + 9 * rowH, w: bw, h: 0.3, isTextBox: true, margin: 0, fontSize: 11, color: C.dim });
  }
}

function slideEscopo() {
  const esc = B.escopo || [];
  if (!esc.length) return;
  const porSlide = 14;
  for (let p = 0; p < esc.length; p += porSlide) {
    const s = novoSlide("escopo");
    eyebrow(s, "Escopo do projeto");
    titulo(s, "O que vamos entregar" + (esc.length > porSlide ? ` (${p / porSlide + 1})` : ""));
    const pag = esc.slice(p, p + porSlide);
    const cols = pag.length > 7 ? 2 : 1, colW = (W - 2 * MX - (cols - 1) * 0.4) / cols;
    pag.forEach((e, i) => {
      const col = Math.floor(i / 7), row = i % 7;
      const x = MX + col * (colW + 0.4), y = 1.95 + row * 0.66;
      card(s, x, y, colW, 0.54);
      dot(s, x + 0.2, y + 0.17, 0.2, st(e.status).cor);
      s.addText(e.entrega, { x: x + 0.55, y, w: colW - 2.4, h: 0.54, isTextBox: true, margin: 0, fontSize: fit(e.entrega, colW - 2.4, 0.5, 15, 11), color: C.text, valign: "middle" });
      s.addText(st(e.status).rotulo, { x: x + colW - 1.85, y, w: 1.7, h: 0.54, isTextBox: true, margin: 0, fontSize: 11, color: C.muted, align: "right", valign: "middle" });
    });
  }
}

function slideAcessos() {
  const ac = B.acessos || [];
  if (!ac.length) return;
  const s = novoSlide("acessos");
  eyebrow(s, "Onboarding");
  titulo(s, "Acessos e ferramentas");
  const cols = 3, gap = 0.3, cw = (W - 2 * MX - (cols - 1) * gap) / cols;
  const rows = Math.ceil(Math.min(ac.length, 12) / cols);
  const ch = Math.min(1.25, (4.2 - (rows - 1) * gap) / rows);
  ac.slice(0, 12).forEach((a, i) => {
    const x = MX + (i % cols) * (cw + gap), y = 1.95 + Math.floor(i / cols) * (ch + gap);
    card(s, x, y, cw, ch);
    const ok = a.status === "ok";
    const cor = ok ? STATUS.concluido.cor : a.status === "nao_se_aplica" ? STATUS.informacao.cor : STATUS.aguardando.cor;
    dot(s, x + 0.22, y + 0.24, 0.24, cor);
    s.addText(a.plataforma, { x: x + 0.6, y: y + 0.12, w: cw - 0.75, h: 0.4, isTextBox: true, margin: 0, fontSize: fit(a.plataforma, cw - 0.75, 0.4, 15, 11, 1.1), bold: true, color: C.text, valign: "middle" });
    const sub = (ok ? "Acesso OK" : a.status === "nao_se_aplica" ? "Não se aplica" : "Pendente") + (a.obs ? " · " + a.obs : "");
    s.addText(sub, { x: x + 0.6, y: y + 0.58, w: cw - 0.75, h: ch - 0.66, isTextBox: true, margin: 0, fontSize: fit(sub, cw - 0.75, ch - 0.66, 12, 10), color: C.muted, valign: "top" });
  });
  s.addText("Senhas não ficam neste documento: use acesso delegado (Business Manager, Google Ads, LinkedIn) ou o gerenciador de senhas da agência.", {
    x: MX, y: H - 1.15, w: W - 2 * MX, h: 0.35, isTextBox: true, margin: 0, fontSize: 11, italic: true, color: C.dim, valign: "middle",
  });
}

// ---------- metodologia ----------
const METODO = {
  influenciador_vs_empresa(s) {
    eyebrow(s, "Metodologia");
    titulo(s, "Conteúdo de influenciador e tráfego para empresas são mundos diferentes");
    const cw = (W - 2 * MX - 0.4) / 2;
    [["Influenciador", "Vive de entretenimento.", "O algoritmo entrega PESSOAS para quem entretém."],
     ["Empresa", "Vive de resolver problemas.", "O algoritmo entrega CLIENTES para quem anuncia."]].forEach(([t, a, b], i) => {
      const x = MX + i * (cw + 0.4);
      card(s, x, 2.1, cw, 3.4, i ? C.card2 : C.card);
      s.addText(t, { x: x + 0.4, y: 2.4, w: cw - 0.8, h: 0.6, isTextBox: true, margin: 0, fontSize: 26, bold: true, color: i ? ACC : C.muted });
      s.addText(a, { x: x + 0.4, y: 3.15, w: cw - 0.8, h: 0.6, isTextBox: true, margin: 0, fontSize: 20, color: C.text });
      s.addText(b, { x: x + 0.4, y: 3.95, w: cw - 0.8, h: 1.2, isTextBox: true, margin: 0, fontSize: 16, color: C.muted });
    });
  },
  funil_oferta_direta(s) {
    eyebrow(s, "Metodologia · Funil");
    titulo(s, "Estrutura de funil de vendas com oferta direta");
    const f = CLI.funil || {};
    const etapas = [["Anúncio", f.alcance || "10.000", "alcance"], ["Página de Vendas", f.leads || "700", "leads (qualificados e não)"], ["WhatsApp", f.qualificados || "20", "leads qualificados"]];
    const cw = 3.2, gap = (W - 2 * MX - 3 * cw) / 2;
    etapas.forEach(([t, n, l], i) => {
      const x = MX + i * (cw + gap);
      card(s, x, 2.05, cw, 1.15, C.card2);
      s.addText(t, { x, y: 2.05, w: cw, h: 1.15, isTextBox: true, margin: 0, align: "center", valign: "middle", fontSize: 20, bold: true, color: C.text });
      if (i < 2) seta(s, x + cw + 0.15, 2.62, x + cw + gap - 0.15, ACC);
      s.addText(n, { x, y: 3.45, w: cw, h: 0.85, isTextBox: true, margin: 0, align: "center", fontSize: 44, bold: true, color: ACC });
      s.addText(l, { x, y: 4.3, w: cw, h: 0.4, isTextBox: true, margin: 0, align: "center", fontSize: 13, color: C.muted });
    });
    const met = [["Alcance → Page view", "CPC"], ["Page view → Conversa", "% conversão da página"], ["Conversa → Venda", "CPA"]];
    met.forEach(([a, b], i) => {
      const x = MX + i * (cw + gap);
      s.addText([{ text: a, options: { color: C.muted, breakLine: true } }, { text: b, options: { color: C.text, bold: true } }], {
        x, y: 5.0, w: cw, h: 0.8, isTextBox: true, margin: 0, align: "center", fontSize: 13,
      });
    });
    s.addText("O pixel acompanha cada etapa: a meta é ler onde o funil vaza e otimizar o ponto certo.", { x: MX, y: 6.05, w: W - 2 * MX, h: 0.4, isTextBox: true, margin: 0, fontSize: 12, italic: true, color: C.dim, align: "center" });
  },
  video_15s(s) {
    eyebrow(s, "Metodologia · Criativo");
    titulo(s, "Estrutura de vídeo conversível de 15 segundos");
    const fases = [
      ["0–3s", "Hook", "Captura de atenção com benefício", "Parar a rolagem imediatamente.", 3],
      ["3–12s", "Transformação", "Apresentação da solução", "Mostrar o que muda quando a pessoa tem o produto.", 9],
      ["12–15s", "CTA", "Curtíssimo", "Dizer exatamente o que fazer agora (ex.: chamar no WhatsApp).", 3],
    ];
    const total = 15, bw = W - 2 * MX; let x = MX;
    fases.forEach(([tempo, nome, sub, obj, dur], i) => {
      const w = (bw * dur) / total - 0.08;
      s.addShape(pres.ShapeType.rect, { x, y: 2.15, w, h: 0.55, fill: { color: i === 1 ? C.card2 : ACC }, line: { color: C.bg, width: 0 } });
      s.addText(tempo, { x, y: 2.15, w, h: 0.55, isTextBox: true, margin: 0, align: "center", valign: "middle", fontSize: 14, bold: true, color: i === 1 ? C.text : textOn(ACC) });
      s.addText(nome, { x, y: 2.95, w, h: 0.5, isTextBox: true, margin: 0, fontSize: 20, bold: true, color: C.text, align: i === 1 ? "center" : "left" });
      s.addText(sub, { x, y: 3.45, w, h: 0.6, isTextBox: true, margin: 0, fontSize: 13, color: ACC, valign: "top", align: i === 1 ? "center" : "left" });
      s.addText(obj, { x, y: 4.1, w, h: 1.2, isTextBox: true, margin: 0, fontSize: 14, color: C.muted, valign: "top", align: i === 1 ? "center" : "left" });
      x += (bw * dur) / total;
    });
    s.addText("Fundo de funil · marketing direto de oferta direta", { x: MX, y: 5.9, w: W - 2 * MX, h: 0.4, isTextBox: true, margin: 0, fontSize: 12, italic: true, color: C.dim });
  },
  ecossistema_3_fases(s) {
    eyebrow(s, "Metodologia · Plano");
    titulo(s, "Estrutura do ecossistema de marketing");
    const fases = [
      ["Fase 1", "Narrativa, Big Idea e Oferta", ["Definição da narrativa e Big Idea", "Estruturação da oferta", "Otimização do perfil (vitrine)"]],
      ["Fase 2", "Aquisição ativa", ["Criação de material digital", "Ativação das campanhas", "Rotina de nutrição semanal"]],
      ["Fase 3", "Comercial", ["Instalação do SDR (filtro)", "Calls de fechamento (closer)", "Sistema de follow-up"]],
    ];
    const cw = (W - 2 * MX - 0.6) / 3;
    fases.forEach(([f, t, bs], i) => {
      const x = MX + i * (cw + 0.3);
      card(s, x, 2.0, cw, 4.1);
      s.addText(f.toUpperCase(), { x: x + 0.35, y: 2.25, w: cw - 0.7, h: 0.35, isTextBox: true, margin: 0, fontSize: 12, bold: true, charSpacing: 2, color: ACC });
      s.addText(t, { x: x + 0.35, y: 2.65, w: cw - 0.7, h: 0.9, isTextBox: true, margin: 0, fontSize: 20, bold: true, color: C.text, valign: "top" });
      s.addText(bs.map((b, j) => ({ text: b, options: { bullet: { indent: 16 }, breakLine: j < bs.length - 1, paraSpaceAfter: 8 } })), {
        x: x + 0.35, y: 3.7, w: cw - 0.7, h: 2.2, isTextBox: true, margin: 0, fontSize: 15, color: C.muted, valign: "top",
      });
    });
  },
  gatilhos_mentais(s) {
    eyebrow(s, "Metodologia · Copy");
    titulo(s, "Gatilhos mentais que usamos na comunicação");
    const g = [["Escassez", "Poucas vagas ou unidades"], ["Urgência", "Prazo para agir"], ["Autoridade", "Quem fala entende do assunto"], ["Prova social", "Clientes e resultados reais"], ["Reciprocidade", "Entregar valor antes de pedir"], ["Medo de perda", "O custo de não agir"]];
    const cols = 3, cw = (W - 2 * MX - 0.6) / cols;
    g.forEach(([t, d], i) => {
      const x = MX + (i % cols) * (cw + 0.3), y = 2.05 + Math.floor(i / cols) * 2.0;
      card(s, x, y, cw, 1.7);
      dot(s, x + 0.35, y + 0.4, 0.5, i % 2 ? C.card2 : ACC);
      s.addText(String(i + 1), { x: x + 0.35, y: y + 0.4, w: 0.5, h: 0.5, isTextBox: true, margin: 0, align: "center", valign: "middle", fontSize: 16, bold: true, color: i % 2 ? C.text : textOn(ACC) });
      s.addText(t, { x: x + 1.1, y: y + 0.35, w: cw - 1.4, h: 0.6, isTextBox: true, margin: 0, fontSize: 20, bold: true, color: C.text, valign: "middle" });
      s.addText(d, { x: x + 1.1, y: y + 0.95, w: cw - 1.4, h: 0.55, isTextBox: true, margin: 0, fontSize: 14, color: C.muted, valign: "top" });
    });
  },
  organismo_vivo(s) {
    eyebrow(s, "Metodologia · Página de vendas");
    titulo(s, "A página de vendas é um organismo vivo");
    const passos = ["Anúncio traz o contato", "Surge uma objeção", "Atendimento treinado registra", "Agência resolve a objeção na página", "Próximo cliente já chega convencido"];
    const n = passos.length, gap = 0.35, cw = (W - 2 * MX - (n - 1) * gap) / n;
    passos.forEach((p, i) => {
      const x = MX + i * (cw + gap);
      dot(s, x + cw / 2 - 0.45, 2.3, 0.9, i === 3 ? ACC : C.card2);
      s.addText(String(i + 1), { x: x + cw / 2 - 0.45, y: 2.3, w: 0.9, h: 0.9, isTextBox: true, margin: 0, align: "center", valign: "middle", fontSize: 24, bold: true, color: i === 3 ? textOn(ACC) : C.text });
      if (i < n - 1) seta(s, x + cw / 2 + 0.55, 2.75, x + cw + gap + cw / 2 - 0.55);
      s.addText(p, { x, y: 3.45, w: cw, h: 1.2, isTextBox: true, margin: 0, align: "center", valign: "top", fontSize: 15, color: C.text });
    });
    s.addText("Cada objeção tratada vira um bloco da página. A página melhora a cada venda.", { x: MX, y: 5.3, w: W - 2 * MX, h: 0.5, isTextBox: true, margin: 0, align: "center", fontSize: 16, italic: true, color: C.muted });
  },
  aquisicao_ativa(s) {
    eyebrow(s, "Metodologia · Aquisição");
    titulo(s, "Estrutura de aquisição ativa");
    const camadas = [["Topo", "Anúncios de atração", "Reconhecimento da marca"], ["Meio", "Feed de nutrição", "Conquistar novos clientes"], ["Fundo", "Oferta direta + WhatsApp", "Impulsionar as vendas"]];
    camadas.forEach(([n, t, o], i) => {
      const w = 7.2 - i * 1.6, x = MX + (7.2 - w) / 2, y = 2.05 + i * 1.35;
      s.addShape(pres.ShapeType.roundRect, { x, y, w, h: 1.15, rectRadius: 0.12, fill: { color: i === 2 ? ACC : i === 1 ? C.card2 : C.card }, line: { color: C.bg, width: 0 } });
      s.addText([{ text: n.toUpperCase(), options: { fontSize: 11, bold: true, charSpacing: 2, breakLine: true } }, { text: t, options: { fontSize: 17, bold: true } }], {
        x, y, w, h: 1.15, isTextBox: true, margin: 0, align: "center", valign: "middle", color: i === 2 ? textOn(ACC) : C.text,
      });
      s.addText(o, { x: MX + 7.7, y, w: 4.4, h: 1.15, isTextBox: true, margin: 0, fontSize: 16, color: C.muted, valign: "middle" });
    });
  },
};

function slideMetodologia() {
  const lista = asArr(B.metodologia).filter(k => METODO[k]);
  if (!lista.length) return;
  secao("Metodologia");
  for (const k of lista) { const s = novoSlide("metodo", k); METODO[k](s); }
}

// ---------- seções e itens ----------
function slideDivisoria(sec, idx) {
  const s = novoSlide("secao", sec.id);
  const its = sec.itens || [];
  s.addText(String(idx + 1).padStart(2, "0"), { x: MX, y: 1.4, w: 4, h: 1.6, isTextBox: true, margin: 0, fontSize: 96, bold: true, color: ACC });
  const tW = resolverImg(sec.icone) ? W - 2 * MX - 3.8 : W - 2 * MX;
  s.addText(sec.titulo, { x: MX, y: 3.1, w: tW, h: 1.1, isTextBox: true, margin: 0, valign: "top", fontSize: fit(sec.titulo, tW, 1.1, 44, 24, 1.05), bold: true, color: C.text });
  const sub = [sec.periodo, sec.subtitulo].filter(Boolean).join("  ·  ");
  if (sub) s.addText(sub, { x: MX, y: 4.25, w: tW, h: 0.5, isTextBox: true, margin: 0, fontSize: 18, color: C.muted });
  const cc = contar(its);
  let x = MX;
  ORDEM_STATUS.forEach(k => {
    if (!cc[k]) return;
    dot(s, x, 5.37, 0.22, STATUS[k].cor);
    const label = `${cc[k]} ${STATUS[k].rotulo.toLowerCase()}`;
    s.addText(label, { x: x + 0.32, y: 5.28, w: 2.1, h: 0.4, isTextBox: true, margin: 0, fontSize: 13, color: C.text, valign: "middle" });
    x += 0.4 + label.length * 0.105 + 0.35;
  });
  const icS = resolverImg(sec.icone);
  if (icS) addImgContain(s, icS, W - MX - 3.4, 1.6, 3.2, 3.2);
  if (!its.length) s.addText("Nenhum item ainda", { x: MX, y: 5.28, w: 5, h: 0.4, isTextBox: true, margin: 0, fontSize: 13, color: C.dim });
}

function blocoMeta(s, it, x, y, w, hMax) {
  const nLinhas = 1 + (it.responsavel ? 1 : 0) + (it.prazo ? 1 : 0);
  const nLinks = Math.min(3, asArr(it.link).length);
  const h = Math.min(hMax, 0.35 + nLinhas * 0.85 + (nLinks ? 0.35 + nLinks * 0.6 : 0));
  card(s, x, y, w, h);
  const linhas = [
    ["Tipo", TIPO_ITEM[it.tipo] || it.tipo],
    it.responsavel && ["Responsável", it.responsavel],
    it.prazo && ["Prazo", fmtData(it.prazo)],
  ].filter(Boolean);
  let yy = y + 0.3;
  linhas.forEach(([k, v]) => {
    s.addText(k.toUpperCase(), { x: x + 0.3, y: yy, w: w - 0.6, h: 0.3, isTextBox: true, margin: 0, fontSize: 10, bold: true, charSpacing: 1, color: C.dim });
    s.addText(v, { x: x + 0.3, y: yy + 0.3, w: w - 0.6, h: 0.4, isTextBox: true, margin: 0, fontSize: 15, color: C.text });
    yy += 0.85;
  });
  const links = asArr(it.link);
  if (links.length) {
    s.addText("LINK", { x: x + 0.3, y: yy, w: w - 0.6, h: 0.3, isTextBox: true, margin: 0, fontSize: 10, bold: true, charSpacing: 1, color: C.dim });
    const avail = y + h - (yy + 0.3) - 0.2;
    links.slice(0, 3).forEach((l, i) => {
      const hh = Math.min(0.75, avail / Math.min(3, links.length));
      s.addText([{ text: l, options: { hyperlink: { url: l } } }], {
        x: x + 0.3, y: yy + 0.3 + i * hh, w: w - 0.6, h: hh, isTextBox: true, margin: 0, valign: "top",
        fontSize: fit(l, w - 0.6, hh, 12, 9), color: ACC,
      });
    });
  }
}

// Layout "pauta de reunião": imagem grande no topo, headline centralizada, apoio curto.
function chips(s, textos, yTopo, maxLinhas = 2) {
  const fs_ = 13, cw = (fs_ / 72) * 0.55, h = 0.42, gap = 0.14, maxW = W - 2 * MX - 1.0;
  const linhas = [[]]; let larg = 0;
  for (const t of textos) {
    const w = Math.min(maxW, t.length * cw + 0.5);
    if (larg + w > maxW && linhas[linhas.length - 1].length) { linhas.push([]); larg = 0; }
    linhas[linhas.length - 1].push([t, w]); larg += w + gap;
  }
  const usadas = linhas.slice(0, maxLinhas);
  usadas.forEach((ln, r) => {
    const total = ln.reduce((a, [, w]) => a + w, 0) + gap * (ln.length - 1);
    let x = (W - total) / 2;
    ln.forEach(([t, w]) => {
      s.addText(t, { shape: pres.ShapeType.roundRect, rectRadius: 0.21, x, y: yTopo + r * (h + 0.12), w, h, margin: 0,
        align: "center", valign: "middle", fill: { color: C.card2 }, line: { color: C.line, width: 0.75 },
        fontSize: fit(t, w - 0.3, h, fs_, 10, 1.0), color: C.text });
      x += w + gap;
    });
  });
  return yTopo + usadas.length * (h + 0.12);
}
function visualTopo(s, it, y, h) {
  const img = resolverImg(it.imagem), ic = resolverImg(it.icone);
  if (img) { addImgContain(s, img, W / 2 - 4.2, y, 8.4, h); return true; }
  if (ic) { addImgContain(s, ic, W / 2 - h / 2, y, h, h); return true; }
  return false;
}

const RENDER = {
  pauta(s, it) {
    const temVisual = visualTopo(s, it, 1.35, 2.45);
    let y = temVisual ? 4.0 : 2.4;
    const tw = W - 2 * MX - 1.0;
    s.addText(it.titulo || "(sem título)", { x: MX + 0.5, y, w: tw, h: 1.05, isTextBox: true, margin: 0, align: "center", valign: "middle",
      fontFace: FONT_H, fontSize: fit(it.titulo, tw, 1.05, 34, 20, 1.1), bold: true, color: C.text });
    y += 1.25;
    if (it.descricao) {
      s.addText(it.descricao, { x: MX + 0.5, y, w: tw, h: 0.55, isTextBox: true, margin: 0, align: "center", valign: "top",
        fontSize: fit(it.descricao, tw, 0.55, 17, 11, 1.2), color: C.muted });
      y += 0.65;
    }
    const tops = asArr(it.itens).map(b => (typeof b === "string" ? b : b.texto)).filter(Boolean);
    if (tops.length) y = chips(s, tops.slice(0, 8), y, temVisual ? 2 : 3);
    const links = asArr(it.link);
    if (links.length && y < 6.25) {
      const l = links[0], mais = links.length > 1 ? `  (+${links.length - 1} nas notas)` : "";
      s.addText([{ text: l, options: { hyperlink: { url: l }, color: ACC } }, { text: mais, options: { color: C.dim } }], {
        x: MX + 0.5, y: Math.max(y + 0.05, 6.0), w: tw, h: 0.32, isTextBox: true, margin: 0, align: "center",
        fontSize: fit(l + mais, tw, 0.32, 12, 9, 1.0) });
    }
  },
  padrao(s, it) {
    const temImg = it.imagem && fs.existsSync(path.isAbsolute(it.imagem) ? it.imagem : path.join(baseDir, it.imagem));
    const lw = temImg ? 6.3 : 7.6;
    const parts = corpoTexto(it);
    if (parts.length) addCorpo(s, parts, MX, 1.95, lw, 4.6);
    else s.addText("Sem detalhes ainda. Adicione descrição, tópicos, link ou print.", { x: MX, y: 1.95, w: lw, h: 0.5, isTextBox: true, margin: 0, fontSize: 14, italic: true, color: C.dim });
    if (temImg) imagem(s, it.imagem, MX + lw + 0.4, 1.95, W - 2 * MX - lw - 0.4, 4.6);
    else blocoMeta(s, it, W - MX - 3.9, 1.95, 3.9, 4.6);
  },
  roteiro(s, it) {
    const cenas = asArr(it.cenas);
    const temTopo = !!it.descricao;
    if (temTopo) s.addText(it.descricao, { x: MX, y: 1.75, w: W - 2 * MX, h: 0.5, isTextBox: true, margin: 0, fontSize: fit(it.descricao, W - 2 * MX, 0.5, 15, 11), color: C.muted, valign: "top" });
    const y0 = temTopo ? 2.4 : 2.0, n = Math.max(1, cenas.length), gap = 0.25;
    const cw = (W - 2 * MX - (n - 1) * gap) / n, ch = it.direcao ? 3.2 : 4.15;
    const maior = cenas.reduce((m, c) => Math.max(m, (c.texto || "").length), 0);
    const size = fit("x".repeat(maior), cw - 0.5, ch - 1.15, 17, 11, 1.3);
    cenas.forEach((c, i) => {
      const x = MX + i * (cw + gap);
      card(s, x, y0, cw, ch, i === 0 ? C.card2 : C.card);
      s.addText(c.tempo || "", { shape: pres.ShapeType.roundRect, rectRadius: 0.15, x: x + 0.25, y: y0 + 0.25, w: 1.3, h: 0.32, margin: 0, align: "center", valign: "middle", fill: { color: ACC }, fontSize: 11, bold: true, color: textOn(ACC) });
      s.addText(c.etapa || "", { x: x + 0.25, y: y0 + 0.65, w: cw - 0.5, h: 0.4, isTextBox: true, margin: 0, fontSize: 16, bold: true, color: C.text });
      s.addText(c.texto ? `“${c.texto}”` : "", { x: x + 0.25, y: y0 + 1.1, w: cw - 0.5, h: ch - 1.25, isTextBox: true, margin: 0, valign: "top", fontSize: size, color: "D4D4D8" });
    });
    if (it.direcao) {
      const y = y0 + ch + 0.2;
      s.addText([{ text: "Direção de gravação: ", options: { bold: true, color: C.text } }, { text: it.direcao, options: { color: C.muted } }], {
        x: MX, y, w: W - 2 * MX, h: 6.65 - y, isTextBox: true, margin: 0, valign: "top", fontSize: fit(it.direcao, W - 2 * MX, 6.65 - y, 14, 10),
      });
    }
  },
  narrativa(s, it) {
    const blocos = asArr(it.blocos);
    if (!blocos.length) return RENDER.padrao(s, it);
    const total = blocos.reduce((a, b) => a + Math.max(60, (b.texto || "").length), 0);
    const areaH = 4.6 - (blocos.length - 1) * 0.15;
    const plano = blocos.map(b => b.texto).join("\n");
    const size = fit(plano, W - 2 * MX - 3.0, areaH - 0.2 * blocos.length, 16, 10, 1.3);
    let y = 1.95;
    blocos.forEach(b => {
      const h = Math.max(0.6, (areaH * Math.max(60, (b.texto || "").length)) / total);
      card(s, MX, y, W - 2 * MX, h);
      s.addText(b.rotulo || "", { x: MX + 0.25, y, w: 2.4, h, isTextBox: true, margin: 0, valign: "middle", fontSize: 14, bold: true, color: ACC });
      s.addText(b.texto || "", { x: MX + 2.8, y, w: W - 2 * MX - 3.05, h, isTextBox: true, margin: 0, valign: "middle", fontSize: size, color: C.text });
      y += h + 0.15;
    });
  },
  link(s, it) {
    const links = asArr(it.link);
    card(s, MX, 2.0, W - 2 * MX, 2.2, C.card2);
    s.addText(it.descricao || "Abrir link", { x: MX + 0.4, y: 2.2, w: W - 2 * MX - 0.8, h: 0.7, isTextBox: true, margin: 0, fontSize: fit(it.descricao, W - 2 * MX - 0.8, 0.7, 20, 13), color: C.text, valign: "top" });
    links.slice(0, 3).forEach((l, i) => {
      s.addText([{ text: l, options: { hyperlink: { url: l } } }], { x: MX + 0.4, y: 3.0 + i * 0.38, w: W - 2 * MX - 0.8, h: 0.36, isTextBox: true, margin: 0, fontSize: fit(l, W - 2 * MX - 0.8, 0.36, 15, 9), color: ACC });
    });
    const bs = asArr(it.itens).map(b => ({ t: typeof b === "string" ? b : b.texto, b: true }));
    if (bs.length) addCorpo(s, bs, MX, 4.5, W - 2 * MX, 2.0, 16);
    else if (imagem(s, it.imagem, MX, 4.4, W - 2 * MX, 2.15)) { /* print */ }
  },
  ajuste_site(s, it) {
    const url = it.url || asArr(it.link)[0] || "";
    card(s, MX, 1.85, W - 2 * MX, 0.55, C.card2);
    ["FF5F57", "FEBC2E", "28C840"].forEach((c, i) => dot(s, MX + 0.22 + i * 0.28, 2.03, 0.18, c));
    s.addText(url ? [{ text: url, options: { hyperlink: { url } } }] : "URL da página", {
      x: MX + 1.2, y: 1.85, w: W - 2 * MX - 1.4, h: 0.55, isTextBox: true, margin: 0, valign: "middle", fontSize: fit(url, W - 2 * MX - 1.4, 0.5, 14, 9), color: C.muted,
    });
    const temImg = it.imagem && imagem(s, it.imagem, W - MX - 4.6, 2.6, 4.6, 3.95);
    const lw = temImg ? W - 2 * MX - 4.9 : W - 2 * MX;
    let y = 2.6;
    if (it.descricao) {
      const hh = 0.6;
      s.addText(it.descricao, { x: MX, y, w: lw, h: hh, isTextBox: true, margin: 0, valign: "top", fontSize: fit(it.descricao, lw, hh, 14, 11), color: C.muted });
      y += hh + 0.05;
    }
    const aj = asArr(it.ajustes).concat(asArr(it.itens));
    const avail = 6.55 - y, rowH = Math.min(0.62, avail / Math.max(1, aj.length));
    const maior = aj.reduce((m, a) => Math.max(m, (typeof a === "string" ? a : a.texto || "").length), 0);
    const size = fit("x".repeat(maior), lw - 0.6, rowH - 0.04, 15, 10, 1.2);
    aj.forEach((a, i) => {
      const txt = typeof a === "string" ? a : a.texto, feito = typeof a === "object" && a.feito;
      const yy = y + i * rowH;
      s.addShape(pres.ShapeType.roundRect, { x: MX, y: yy + rowH / 2 - 0.13, w: 0.26, h: 0.26, rectRadius: 0.05, fill: { color: feito ? STATUS.concluido.cor : C.bg }, line: { color: feito ? STATUS.concluido.cor : C.dim, width: 1.25 } });
      s.addText(txt, { x: MX + 0.45, y: yy, w: lw - 0.5, h: rowH, isTextBox: true, margin: 0, valign: "middle", fontSize: size, color: feito ? C.muted : C.text, strike: feito ? "sngStrike" : undefined });
    });
  },
  metricas(s, it) {
    const k = asArr(it.kpis).slice(0, 8);
    const cols = Math.min(4, k.length || 1), rows = Math.ceil(k.length / cols) || 1;
    const gap = 0.3, cw = (W - 2 * MX - (cols - 1) * gap) / cols, ch = Math.min(1.8, (3.6 - (rows - 1) * gap) / rows);
    if (it.descricao) s.addText(it.descricao, { x: MX, y: 1.75, w: W - 2 * MX, h: 0.45, isTextBox: true, margin: 0, fontSize: 15, color: C.muted });
    k.forEach((m, i) => {
      const x = MX + (i % cols) * (cw + gap), y = 2.35 + Math.floor(i / cols) * (ch + gap);
      card(s, x, y, cw, ch);
      s.addText(String(m.valor), { x: x + 0.3, y: y + 0.2, w: cw - 0.6, h: ch * 0.5, isTextBox: true, margin: 0, fontSize: fit(String(m.valor), cw - 0.6, ch * 0.5, 40, 20, 1.0), bold: true, color: ACC, valign: "bottom" });
      s.addText(m.rotulo, { x: x + 0.3, y: y + 0.25 + ch * 0.5, w: cw - 0.6, h: 0.4, isTextBox: true, margin: 0, fontSize: 14, color: C.text });
      if (m.variacao) s.addText(m.variacao, { x: x + 0.3, y: y + 0.6 + ch * 0.5, w: cw - 0.6, h: 0.3, isTextBox: true, margin: 0, fontSize: 11, color: String(m.variacao).trim().startsWith("-") ? "FF6B6B" : STATUS.concluido.cor });
    });
    const links = asArr(it.link);
    if (links[0]) s.addText([{ text: "Dashboard: ", options: { color: C.dim } }, { text: links[0], options: { hyperlink: { url: links[0] }, color: ACC } }], {
      x: MX, y: 6.15, w: W - 2 * MX, h: 0.35, isTextBox: true, margin: 0, fontSize: fit(links[0], W - 2 * MX - 1.2, 0.35, 12, 9),
    });
  },
};

function slideItem(it, sec) {
  const s = novoSlide("item", it.id);
  eyebrow(s, `${sec.titulo}  ·  ${TIPO_ITEM[it.tipo] || it.tipo}`);
  const especial = ["roteiro", "narrativa", "metricas", "ajuste_site"].includes(it.tipo) || it.layout === "detalhe";
  if (especial) {
    const ic = resolverImg(it.icone);
    if (ic) addImgContain(s, ic, MX, 0.7, 0.85, 0.85);
    titulo(s, it.titulo || "(sem título)", ic ? { x: MX + 1.1 } : {});
    (it.layout === "detalhe" ? RENDER.padrao : RENDER[it.tipo])(s, it);
  } else {
    RENDER.pauta(s, it);
  }
  pilula(s, it.status, it.id);
  metaRodape(s, it);
  const tops = asArr(it.itens).map(b => (typeof b === "string" ? b : b.texto));
  const notas = [
    it.titulo, it.descricao, tops.length ? tops.map(t => "• " + t).join("\n") : "",
    asArr(it.link).join("\n"), it.notas, it.icone_credito ? "Imagem: " + it.icone_credito : "", `id: ${it.id}`,
  ].filter(Boolean).join("\n\n");
  s.addNotes(notas);
}

function slidesSecoes() {
  (B.secoes || []).forEach((sec, i) => {
    secao(sec.titulo.slice(0, 60));
    slideDivisoria(sec, i);
    for (const it of sec.itens || []) slideItem(it, sec);
  });
}

// ---------- fechamento ----------
function slidePendencias() {
  const prio = { apresentar: 0, aguardando: 1, validar: 2, a_fazer: 3 };
  const abertos = allItems().filter(i => i.status in prio).sort((a, b) => prio[a.status] - prio[b.status] || String(a.prazo || "9").localeCompare(String(b.prazo || "9")));
  if (!abertos.length) return;
  secao("Próximos passos");
  const porSlide = 9;
  for (let p = 0; p < abertos.length; p += porSlide) {
    const s = novoSlide("pendencias");
    eyebrow(s, "Para a próxima reunião");
    titulo(s, "Pendências e próximos passos" + (abertos.length > porSlide ? ` (${p / porSlide + 1}/${Math.ceil(abertos.length / porSlide)})` : ""));
    const cols = [["", 0.35], ["Item", 5.4], ["Seção", 3.4], ["Responsável", 1.6], ["Prazo", 1.35]];
    let x = MX;
    cols.forEach(([t, w]) => { s.addText(t.toUpperCase(), { x, y: 1.85, w, h: 0.3, isTextBox: true, margin: 0, fontSize: 10, bold: true, charSpacing: 1, color: C.dim }); x += w; });
    abertos.slice(p, p + porSlide).forEach((it, i) => {
      const y = 2.25 + i * 0.47;
      if (i % 2 === 0) s.addShape(pres.ShapeType.rect, { x: MX - 0.1, y: y - 0.04, w: W - 2 * MX + 0.2, h: 0.45, fill: { color: C.card }, line: { color: C.card, width: 0 } });
      dot(s, MX + 0.02, y + 0.11, 0.17, st(it.status).cor);
      const vals = [`${it.titulo}`, it._secao.titulo, it.responsavel || "—", fmtData(it.prazo) || "—"];
      let xx = MX + 0.35;
      vals.forEach((v, j) => {
        const w = cols[j + 1][1] - 0.15;
        s.addText(v, { x: xx, y: y - 0.04, w, h: 0.45, isTextBox: true, margin: 0, valign: "middle", fontSize: fit(v, w, 0.42, 13, 11, 1.1), color: j === 0 ? C.text : C.muted });
        xx += cols[j + 1][1];
      });
    });
  }
}

function slideHistorico() {
  const h = asArr(B.historico).slice(-10).reverse();
  if (!h.length) return;
  const s = novoSlide("historico");
  eyebrow(s, "Registro");
  titulo(s, "Últimas atualizações");
  h.forEach((e, i) => {
    const y = 1.95 + i * 0.44;
    s.addText(fmtData(e.data), { x: MX, y, w: 1.5, h: 0.4, isTextBox: true, margin: 0, fontSize: 12, color: C.dim, valign: "middle" });
    s.addText(e.acao, { x: MX + 1.6, y, w: W - 2 * MX - 1.6, h: 0.4, isTextBox: true, margin: 0, fontSize: fit(e.acao, W - 2 * MX - 1.6, 0.4, 14, 10), color: C.text, valign: "middle" });
  });
}

function slideCreditos() {
  const cred = new Set();
  for (const sec of B.secoes || []) {
    if (sec.icone_credito) cred.add(sec.icone_credito);
    for (const it of sec.itens || []) if (it.icone_credito) cred.add(it.icone_credito);
  }
  if (!cred.size) return;
  const s = novoSlide("creditos");
  eyebrow(s, "Créditos");
  titulo(s, "Imagens e ícones");
  const lista = [...cred].sort().slice(0, 14);
  s.addText(lista.map((c, i) => ({ text: c, options: { bullet: { indent: 16 }, breakLine: i < lista.length - 1, paraSpaceAfter: 6 } })), {
    x: MX, y: 1.95, w: W - 2 * MX, h: 4.3, isTextBox: true, margin: 0, valign: "top", fontSize: 14, color: C.muted,
  });
}

function slideEncerramento() {
  const s = novoSlide("encerramento");
  s.addText(B.frase_final || "Marketing não é opinião. É decisão.", {
    x: MX, y: 2.4, w: W - 2 * MX, h: 1.6, isTextBox: true, margin: 0, align: "center", valign: "middle", fontSize: 40, bold: true, color: C.text,
  });
  ORDEM_STATUS.forEach((k, i) => dot(s, W / 2 - (ORDEM_STATUS.length * 0.42) / 2 + i * 0.42 + 0.08, 4.4, 0.24, STATUS[k].cor));
}

// ---------- montar ----------
secao("Abertura");
slideLogoCliente();
slideLogoAgencia();
secao("Visão geral");
slideCapa();
slideLegenda();
slidePainel();
slideEscopo();
slideAcessos();
slideMetodologia();
slidesSecoes();
slidePendencias();
secao("Encerramento");
slideHistorico();
slideCreditos();
slideEncerramento();

pres.writeFile({ fileName: outPath }).then(f => console.log(f));
