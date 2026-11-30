# Formato do `backlog.json`

```jsonc
{
  "agencia": {
    "nome": "VISKOO",
    "logo": "imagens/logo-agencia.png",          // tela 2 + canto dos slides; omitido = assets/agencia-logo.png (VISKOO); null = só texto
    "icone": "imagens/icone-agencia.png"         // opcional: aparece acima da logo na tela 2
  },
  "cliente": {
    "codigo": "C099", "nome": "Clínica Sorriso Vivo",
    "logo": "imagens/logo-cliente.png",          // tela 1 (sem logo = nome do cliente)
    "logo_fundo": "FFFFFF",                      // fundo da tela 1 (o comando `logo` escolhe sozinho)
    "tipo": "marketing",                         // marketing | site | weeks
    "segmento": "...", "oferta": "...", "responsavel": "...",
    "inicio": "2026-11-02", "site": "https://...",
    "cor": "1FB6A6",                             // destaque (hex, sem #)
    "funil": { "alcance": "10.000", "leads": "700", "qualificados": "20" }  // números do slide de funil
  },
  "metodologia": ["ecossistema_3_fases", "funil_oferta_direta", ...],      // slides de metodologia, na ordem
  "escopo":  [ { "entrega": "Landing page", "status": "a_fazer" } ],
  "acessos": [ { "plataforma": "Google Ads", "status": "ok|pendente|nao_se_aplica", "obs": "..." } ],
  "secoes": [
    { "id": "s01", "titulo": "Fase 1 · ...", "subtitulo": "...", "periodo": "02 a 06 de novembro de 2026",
      "itens": [ { ...item... } ] }
  ],
  "frase_final": "Marketing não é opinião. É decisão.",
  "historico": [ { "data": "2026-11-27", "acao": "..." } ],   // preenchido pelo backlog.py
  "atualizado_em": "2026-11-27"
}
```

Slides de metodologia disponíveis: `influenciador_vs_empresa`, `ecossistema_3_fases`, `funil_oferta_direta`, `video_15s`, `aquisicao_ativa`, `gatilhos_mentais`, `organismo_vivo`. Use `[]` para não mostrar nenhum.

## Campos comuns de item

| campo | uso |
|---|---|
| `id` | `i001`… gerado pelo `backlog.py` (não renumerar) |
| `tipo` | define o layout do slide (ver abaixo) |
| `titulo` | ação clara, até ~70 caracteres |
| `status` | `informacao` `a_fazer` `aguardando` `apresentar` `validar` `concluido` |
| `descricao` | parágrafo curto |
| `itens` | lista de tópicos (strings) |
| `link` | string ou lista de URLs (até 3 aparecem) |
| `responsavel`, `prazo` | "Agência" / "Cliente" / nome; `AAAA-MM-DD` |
| `icone_busca` | palavras-chave em inglês para o ícone, alternativas com `\|` (ex.: `"handshake\|deal"`) |
| `icone` | PNG do ícone (preenchido por `icones` / `icone`), grande no topo do slide |
| `icone_fonte`, `icone_credito` | origem e atribuição (vão para o slide de créditos) |
| `imagem` | print/foto real relativo à pasta do cliente; tem prioridade sobre o ícone |
| `layout` | `"detalhe"` força o layout de conteúdo (texto + card) em vez do layout de pauta |
| `notas` | anotações do apresentador: o lugar dos detalhes (não aparece no slide) |
| `atualizado_em` | automático |

## Tipos de item

**`tarefa` / `informacao` / `lista` / `reuniao` / `link`**: layout de **pauta**, com a imagem/ícone grande no topo, a headline centralizada, a `descricao` como linha de apoio, os `itens` como pílulas (até 4 recomendados) e o primeiro link embaixo. Responsável e prazo aparecem ao lado da pílula de status. Seções também aceitam `icone_busca`/`icone`, que aparecem na divisória.

**`roteiro`**: cards lado a lado por cena.
```json
{ "tipo": "roteiro", "titulo": "Roteiro · Hook da dentadura",
  "descricao": "(opcional) objetivo do anúncio",
  "cenas": [ { "tempo": "0–3s", "etapa": "Hook", "texto": "..." },
             { "tempo": "3–12s", "etapa": "Transformação", "texto": "..." },
             { "tempo": "12–15s", "etapa": "CTA", "texto": "..." } ],
  "direcao": "Cena, locação, quem fala, cortes." }
```

**`narrativa`**: blocos rótulo + texto empilhados.
```json
{ "tipo": "narrativa", "titulo": "Narrativa 2 · O jeito velho",
  "blocos": [ { "rotulo": "O problema", "texto": "..." }, { "rotulo": "Inimigo comum", "texto": "..." } ] }
```

**`link`**: card com descrição e URLs clicáveis, com tópicos ou um print embaixo.

**`ajuste_site`**: barra de navegador com a URL e um checklist de ajustes.
```json
{ "tipo": "ajuste_site", "titulo": "Home", "url": "https://site.com/",
  "descricao": "(opcional)", "imagem": "imagens/home.png",
  "ajustes": [ "Subir os logos para logo após o banner", { "texto": "Trocar foto do banner", "feito": true } ] }
```

**`metricas`**: blocos de KPI (até 8) e link do dashboard.
```json
{ "tipo": "metricas", "titulo": "Dashboard · semana 3", "status": "informacao",
  "descricao": "Últimos 7 dias · 17 a 23/11", "link": "https://dashboard...",
  "kpis": [ { "rotulo": "Alcance", "valor": "48.300", "variacao": "+18%" } ] }
```
Uma `variacao` que começa com `-` aparece em vermelho; as outras, em verde. Para custo, em que cair é bom, escreva por extenso (ex.: `"-12% (melhor)"`).

## Ordem dos slides gerados

**Logo do cliente → Logo da agência** → Capa → Legenda → Painel de andamento → Escopo → Acessos → Metodologia → para cada seção: divisória + um slide por item → Pendências (abertos, por prioridade: apresentar, aguardando, validar, a fazer) → Últimas atualizações → Créditos das imagens (se houver) → Encerramento.
