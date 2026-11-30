---
name: backlog-cliente
description: Cria e mantém a apresentação de backlog de clientes da agência (padrão Viskoo) — um deck .pptx + PDF com capa, legenda de status, painel de andamento, escopo, acessos, metodologia, seções (fases ou semanas) com um slide por item, pendências e histórico. Use SEMPRE que o usuário falar em "cliente novo", "onboarding de cliente", "montar/criar backlog", "apresentação de backlog", "atualizar o backlog", "marcar como feito/concluído/aguardando", "adicionar tarefa/item/semana no backlog", "o que está pendente do cliente X", "gerar o PDF do backlog", ou mandar um .pptx de backlog editado à mão para sincronizar — mesmo sem citar a skill. Três modelos: marketing (tráfego + narrativa + comercial), site (páginas e ajustes) e weeks (cronograma semanal IS/CS).
---

# Backlog de cliente

O backlog de cada cliente vive numa pasta com um **`backlog.json` (fonte da verdade)**. A apresentação `.pptx` e o `.pdf` são **gerados** a partir dele: nunca edite o .pptx gerado para mudar conteúdo, mude o JSON e gere de novo.

```
clientes/C022-Nome-do-Cliente/
  backlog.json                                  ← fonte da verdade
  imagens/                                      ← prints, fotos (referenciados por item.imagem)
  C022-Nome do Cliente [Backlog] Marketing.pptx ← gerado
  C022-Nome do Cliente [Backlog] Marketing.pdf  ← gerado
```

Todos os comandos: `python3 <skill>/scripts/backlog.py <comando> ...` (onde `<skill>` é a pasta deste arquivo). Na primeira geração ele instala o `pptxgenjs` sozinho (precisa de Node). O PDF usa o LibreOffice.

## 1. Cliente novo

1. **Colete o mínimo** (pergunte só o que faltar, numa mensagem só):
   - nome do cliente e código (padrão `C0NN`, ex.: `C022`);
   - tipo: `marketing` (tráfego, narrativa, criativos, comercial), `site` (páginas, ajustes, SEO) ou `weeks` (cronograma semanal);
   - segmento, oferta principal, responsável na agência;
   - cor de destaque da marca (hex). Se não houver, use o padrão do modelo;
   - data de início. O padrão é hoje, e no `weeks` as datas das semanas saem dela;
   - **arquivo da logo do cliente** (PNG, de preferência com fundo transparente, ou JPG). Ela vira a **tela 1** do deck. Se ainda não tiver, siga sem ela (a tela 1 mostra o nome) e registre um item "Receber logo em vetor/PNG" como `aguardando`.
2. **Crie a pasta** a partir do modelo:
   ```bash
   python3 <skill>/scripts/backlog.py novo --codigo C022 --nome "Nome" --tipo marketing \
     --segmento "..." --oferta "..." --responsavel "..." --cor 1FB6A6 --inicio 2026-12-01 \
     --logo caminho/logo-do-cliente.png --pasta clientes
   ```
   **Abertura padrão de todo deck:** tela 1 = logo do cliente (fundo branco, ou escuro se a logo for clara, detectado sozinho); tela 2 = logo da agência (VISKOO, de `assets/agencia-logo.png`); tela 3 em diante = capa, legenda etc. A logo da agência também aparece no canto de todos os slides.
3. **Personalize para o cliente.** O modelo traz itens genéricos. Leia `references/metodologia.md` e reescreva o que for específico, por exemplo:
   - as 4 narrativas (blocos com a dor, o inimigo comum, o mecanismo e a oferta *deste* cliente);
   - o roteiro de 15s;
   - o escopo combinado;
   - os acessos que fazem sentido.

   Remova itens que não se aplicam. Edite o `backlog.json` direto quando forem muitas mudanças, ou use `editar` / `item` / `remover`.
   Escreva tudo no **estilo de pauta** (ver "Telas são pautas de reunião", abaixo) e dê a cada item e seção um `icone_busca`.
4. **Busque as imagens** e **gere**; depois entregue os caminhos do .pptx e do .pdf:
   ```bash
   python3 <skill>/scripts/backlog.py icones clientes/C022-Nome
   python3 <skill>/scripts/backlog.py gerar clientes/C022-Nome
   ```
5. **Confira visualmente.** Renderize algumas páginas do PDF (`pdftoppm -jpeg -r 50`) e olhe, principalmente as de texto longo.

## 2. Atualizar um backlog existente

Traduza o pedido em linguagem natural para comandos. Depois de qualquer mudança, **rode `gerar`** e diga o que mudou.

| Pedido do usuário | Comando |
|---|---|
| "o que falta?", "como está o cliente X?" | `listar <pasta>` (ou `--status aguardando`) |
| "a landing page ficou pronta, falta o cliente aprovar" | `status <pasta> validar i011` |
| "aprovaram as narrativas 1 e 2" | `status <pasta> concluido i005 i006` |
| "levar isso pra reunião" | `status <pasta> apresentar <id>` |
| "estamos esperando o cliente mandar o logo" | `status <pasta> aguardando <id> --nota "pedido em 02/12"` |
| "adiciona uma tarefa X na fase 2" | `item <pasta> --secao "Fase 2" --titulo "X" --responsavel Agência --prazo 2026-12-10` |
| "cria a semana que vem" (weeks) | `secao <pasta> --semana`, depois `item` para a pauta |
| "nova seção / fase" | `secao <pasta> --titulo "Fase 4 · Escala"` |
| "roteiro novo de anúncio" | `item <pasta> --tipo roteiro --titulo ... --json '{"cenas":[...],"direcao":"..."}'` |
| "ajustes na página /servicos" | `item <pasta> --tipo ajuste_site --titulo "Serviços" --url https://... --json '{"ajustes":["...", "..."]}'` |
| "atualiza as métricas da semana" | `editar <pasta> <id> --json '{"descricao":"Últimos 7 dias · ...","kpis":[...]}'` |
| "o ajuste 2 da home foi feito" | `editar` com o array `ajustes` completo, marcando `{"texto":"...","feito":true}` |
| "chegou a logo do cliente" (manda o arquivo) | `logo <pasta> arquivo.png` (`--fundo 0E0E10` força a cor de fundo) |
| "outra agência vai apresentar" / "troca a logo da agência" | `logo <pasta> logo.png --de agencia` (e `--de icone` para um ícone acima dela) |
| "esse ícone não tem nada a ver" | `icone <pasta> <id> --busca "termo|alternativa"` |
| manda link/arquivo do Flaticon para um item | `icone <pasta> <id> --url <link>` ou `--arquivo <png>` |
| itens novos sem imagem | `icones <pasta>` (só busca para quem ainda não tem) |
| "acesso do Google Ads liberado" | `acesso <pasta> "Google Ads" --status ok` |
| "entrega X do escopo concluída" | `escopo <pasta> "X" --status concluido` |
| "mudei status no PowerPoint" / mandou um .pptx | `sincronizar <pasta> arquivo.pptx --simular`, mostre o resultado e rode sem `--simular` |

Status aceitos (chave ou rótulo): `informacao` (Informação), `a_fazer` (A fazer), `aguardando` (Aguardando), `apresentar` (Apresentar), `validar` (Feito: validar), `concluido` (Concluído). Apelidos como "feito", "ok", "pendente" e "falar" também funcionam.

Os ids (`i001`…, `s01`…) são estáveis: **nunca renumere** um backlog em andamento, porque os ids aparecem nos slides e no histórico. Quando não souber o id, rode `listar` antes.

## Telas são pautas de reunião

Os slides servem de apoio para **falar** na reunião, não para ler. Por isso:

- **Título = headline** curta, de no máximo ~8 palavras, que já diga o assunto: "Grupo do projeto no WhatsApp", "Landing page no ar", "Recepção treinada nas 5 objeções". Nada de frases longas ou parênteses explicativos.
- **`descricao`**: no máximo uma linha de apoio (opcional).
- **`itens`**: até ~4 tópicos de 2 a 5 palavras cada. Eles aparecem como pílulas embaixo da headline.
- **Todo o resto vai em `notas`**: detalhes, contexto, combinados. As notas aparecem nas anotações do apresentador. O gerador também copia para lá a descrição, os tópicos e todos os links.
- **Toda tela tem imagem** relacionada ao tema, grande no topo (o padrão dos decks da agência). O layout padrão de item é: imagem → headline centralizada → apoio → pílulas. Itens `roteiro`, `narrativa`, `metricas` e `ajuste_site` mantêm o layout de conteúdo, com o ícone pequeno ao lado do título. Para forçar esse layout em outro item, use `"layout": "detalhe"`.

### Imagens e ícones
1. **Automático (padrão).** Preencha `icone_busca` em cada item e seção com palavras-chave **em inglês**. Use `|` para alternativas, do mais específico ao mais genérico: `"whatsapp"`, `"handshake|deal"`, `"google analytics|analytics"`, `"clapperboard|video"`. Nome de marca puxa a logo oficial da marca. Depois rode `icones <pasta>`, que busca em bibliotecas de ícones coloridos de licença aberta (via Iconify: Fluent Color, Flat Color Icons, Streamline Color, Fluent Emoji, SVG Logos, Noto), salva em `imagens/icones/<id>.png` e registra o crédito. Confira o resultado no PDF. Se um ícone não combinar com o tema, troque com `icone <pasta> <id> --busca "outra palavra|alternativa"`.
2. **Flaticon (preferido do usuário).** Quando o usuário mandar um link de imagem do Flaticon (ex.: `https://cdn-icons-png.flaticon.com/512/.../....png`) ou um PNG baixado de lá: `icone <pasta> <id> --url <link>` ou `--arquivo <png>`. O crédito "Flaticon" é registrado. A licença gratuita do Flaticon exige atribuição, e o deck gera sozinho um slide de **créditos** no final. Não faça varredura automática do site do Flaticon: use só links e arquivos que o usuário escolher.
3. **Print ou foto real** (tela do site, criativo, foto do cliente): ponha em `imagens/` e use `"imagem": "imagens/arquivo.png"` no item. Ela tem prioridade sobre o ícone.

## 3. Edição manual pelo usuário

O usuário pode:
- **Editar o `backlog.json`** em qualquer editor e pedir "gera de novo".
- **Mudar o status direto no PowerPoint**, trocando o texto da pílula colorida no canto inferior esquerdo do slide (ex.: "A fazer" → "Concluído"). Depois `sincronizar` lê essas pílulas e atualiza o JSON. Slides que ele **adicionou à mão** aparecem no relatório do `sincronizar` com o texto deles: proponha transformá-los em itens (`item ...`) para não se perderem na próxima geração.

## Regras

- **Nunca grave senhas, tokens ou chaves** no JSON nem nos slides. O slide de acessos mostra só *ok / pendente / não se aplica*. Se o usuário mandar uma senha, não registre: sugira acesso delegado (Business Manager, Google Ads, LinkedIn) ou um gerenciador de senhas.
- Um item = um slide = uma mensagem. Se precisar de mais de 4 pílulas, divida o item ou mande o excesso para `notas`.
- Ao adicionar itens, inclua sempre `--json '{"icone_busca":"..."}'` e rode `icones` antes de `gerar`.
- Prazos em `AAAA-MM-DD`; responsável é "Agência", "Cliente" ou o nome da pessoa.
- Itens `informacao` não contam no % de progresso; use esse status para registros, pautas e métricas.
- Prints e imagens vão em `imagens/` e entram com `"imagem": "imagens/arquivo.png"`.

## Referências

- `references/formato-json.md`: esquema completo do `backlog.json` e de cada tipo de item (tarefa, informacao, lista, reuniao, roteiro, narrativa, link, ajuste_site, metricas), com exemplos.
- `references/metodologia.md`: a metodologia da agência (ecossistema em 3 fases, funil de oferta direta, vídeo de 15s, narrativas, gatilhos, página como organismo vivo, cadência de conteúdo) para escrever o conteúdo de clientes novos.
- `templates/*.json`: modelos de partida. Edite-os para mudar o padrão de todos os clientes novos.
- Exemplo completo: `../exemplo/C099-Clinica-Sorriso-Vivo/` (JSON + PPTX + PDF).
