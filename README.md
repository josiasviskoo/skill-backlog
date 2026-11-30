# skill-backlog

Skill do Claude Code para **criar e manter a apresentação de backlog de clientes** (padrão Viskoo).

- **Cliente novo** → peça ao Claude "monta o backlog do cliente novo X". Ele cria a pasta com o `backlog.json`, personaliza as narrativas, roteiros e escopo, e gera o `.pptx` + `.pdf`.
- **Atualizar** → "a landing page do C022 ficou pronta, falta validar", "cria a semana 5", "aprovaram as narrativas". O Claude atualiza o JSON e gera de novo.
- **Abertura padrão** → tela 1 com a logo do cliente, tela 2 com a logo da agência (VISKOO).
- **Telas = pautas** → cada slide é uma headline curta com uma imagem grande no topo. `icones` busca os ícones sozinho (bibliotecas abertas); para usar um do Flaticon: `icone <pasta> <id> --url <link do PNG>`.
- **Editar você mesmo** → mude o `backlog.json` ou troque o texto da pílula de status direto no PowerPoint e peça "sincroniza".

## Estrutura
```
backlog-cliente/            ← a skill
  SKILL.md                  ← instruções para o Claude
  scripts/backlog.py        ← CLI (novo, listar, status, item, editar, secao, gerar, sincronizar…)
  scripts/gerar_pptx.js     ← gerador do deck (pptxgenjs)
  scripts/icones.js         ← busca/baixa ícones (Iconify → PNG)
  scripts/status.json       ← status, rótulos e cores
  templates/                ← modelos marketing / site / weeks
  assets/agencia-logo.png   ← logo VISKOO (tela 2 e canto dos slides)
  references/               ← metodologia e formato do JSON
exemplo/C099-Clinica-Sorriso-Vivo/   ← exemplo completo (JSON + PPTX + PDF)
```

## Instalação
```bash
ln -s "$PWD/backlog-cliente" ~/.claude/skills/backlog-cliente
cd backlog-cliente/scripts && npm install      # pptxgenjs
```
Requisitos: Python 3, Node 18+ e LibreOffice (para o PDF).

## Uso direto pelo terminal
```bash
B="python3 backlog-cliente/scripts/backlog.py"
$B novo --codigo C022 --nome "Cliente" --tipo marketing --logo logo.png --pasta clientes
$B logo clientes/C022-Cliente nova-logo.png          # tela 1 (logo do cliente)
$B listar clientes/C022-Cliente
$B status clientes/C022-Cliente concluido i001 i002
$B item clientes/C022-Cliente --secao "Fase 2" --titulo "Nova tarefa" --prazo 2026-12-10
$B icones clientes/C022-Cliente                     # imagem para cada item
$B icone clientes/C022-Cliente i004 --url https://cdn-icons-png.flaticon.com/512/.../....png
$B gerar clientes/C022-Cliente
$B sincronizar clientes/C022-Cliente "C022-Cliente [Backlog] Marketing.pptx"
```

> Não registre senhas no backlog: o slide de acessos mostra só ok/pendente.
