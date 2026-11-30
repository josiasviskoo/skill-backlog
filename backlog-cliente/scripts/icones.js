#!/usr/bin/env node
/*
 * Busca e baixa ícones para os itens e seções de um backlog.json (via API pública do Iconify,
 * só bibliotecas coloridas e de licença aberta), converte para PNG e grava em imagens/icones/.
 *
 * Uso: node icones.js backlog.json [--forcar] [--ids i001,i002,s01]
 *   - usa item.icone_busca (palavras em inglês, separadas por "|" como alternativas);
 *     sem icone_busca, usa uma palavra padrão pelo tipo do item.
 *   - pula itens que já têm "icone" com arquivo existente (a não ser com --forcar).
 * Saída: JSON com o que foi baixado/falhou. Também atualiza o backlog.json.
 */
const fs = require("fs");
const path = require("path");
const { Resvg } = require("@resvg/resvg-js");

const API = "https://api.iconify.design";
// ordem de preferência: estilo "flat colorido" parecido com o Flaticon
const SETS = ["fluent-color", "flat-color-icons", "streamline-color", "fluent-emoji-flat", "logos", "noto", "streamline-flex-color"];
const PADRAO_TIPO = {
  tarefa: "task|checklist", informacao: "information|idea", lista: "checklist|list", reuniao: "meeting|calendar",
  link: "link|share", roteiro: "video|clapperboard", narrativa: "megaphone|idea", ajuste_site: "website|browser",
  metricas: "analytics|chart",
};

const args = process.argv.slice(2);
const jsonPath = path.resolve(args[0] || "");
if (!args[0] || !fs.existsSync(jsonPath)) { console.error("Uso: node icones.js backlog.json [--forcar] [--ids i001,s01]"); process.exit(1); }
const forcar = args.includes("--forcar");
const idsArg = args.includes("--ids") ? args[args.indexOf("--ids") + 1].split(",") : null;
const baseDir = path.dirname(jsonPath);
const outDir = path.join(baseDir, "imagens", "icones");
fs.mkdirSync(outDir, { recursive: true });
const B = JSON.parse(fs.readFileSync(jsonPath, "utf8"));

let colecoes = {};
async function getJSON(url) {
  const r = await fetch(url, { headers: { "User-Agent": "backlog-cliente/1.0" } });
  if (!r.ok) throw new Error(`${r.status} ${url}`);
  return r.json();
}
async function buscar(termo) {
  const url = `${API}/search?query=${encodeURIComponent(termo)}&limit=96&prefixes=${SETS.join(",")}`;
  const d = await getJSON(url);
  Object.assign(colecoes, d.collections || {});
  const icons = d.icons || [];
  const slug = termo.toLowerCase().trim().replace(/[^a-z0-9]+/g, "-");
  const valido = i => {
    const [p, n] = i.split(":");
    // logos de marca só quando o termo é o nome da marca (evita "analytics" → logo de outra empresa)
    return p !== "logos" || n === slug || n === slug + "-icon";
  };
  for (const set of SETS) {
    const achado = icons.find(i => i.startsWith(set + ":") && valido(i));
    if (achado) return achado;
  }
  return null;
}
async function baixarPng(icone, destino) {
  const [prefix, name] = icone.split(":");
  const r = await fetch(`${API}/${prefix}/${name}.svg?height=512`, { headers: { "User-Agent": "backlog-cliente/1.0" } });
  if (!r.ok) throw new Error(`${r.status} ao baixar ${icone}`);
  const svg = await r.text();
  const png = new Resvg(svg, { fitTo: { mode: "width", value: 512 }, background: "rgba(0,0,0,0)" }).render().asPng();
  fs.writeFileSync(destino, png);
}

async function resolver(obj, idPadrao) {
  const temArquivo = obj.icone && fs.existsSync(path.isAbsolute(obj.icone) ? obj.icone : path.join(baseDir, obj.icone));
  if (temArquivo && !forcar) return { id: idPadrao, status: "ja_tinha" };
  const termos = String(obj.icone_busca || PADRAO_TIPO[obj.tipo] || "idea").split("|").map(t => t.trim()).filter(Boolean);
  for (const t of termos) {
    const ic = await buscar(t).catch(() => null);
    if (!ic) continue;
    const arq = path.join(outDir, `${idPadrao}.png`);
    await baixarPng(ic, arq);
    const col = colecoes[ic.split(":")[0]] || {};
    obj.icone = path.relative(baseDir, arq);
    obj.icone_fonte = ic;
    obj.icone_credito = `${col.name || ic.split(":")[0]} (${(col.license && col.license.spdx) || "licença aberta"})`;
    return { id: idPadrao, status: "ok", termo: t, icone: ic };
  }
  return { id: idPadrao, status: "nao_encontrado", termos };
}

(async () => {
  const res = [];
  for (const s of B.secoes || []) {
    if ((!idsArg || idsArg.includes(s.id)) && s.icone_busca) res.push(await resolver(s, s.id));
    for (const it of s.itens || []) {
      if (idsArg && !idsArg.includes(it.id)) continue;
      try { res.push(await resolver(it, it.id)); }
      catch (e) { res.push({ id: it.id, status: "erro", erro: String(e.message || e) }); }
    }
  }
  fs.writeFileSync(jsonPath, JSON.stringify(B, null, 2) + "\n");
  console.log(JSON.stringify(res));
})();
