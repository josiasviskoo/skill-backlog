#!/usr/bin/env python3
"""
backlog.py — cria e mantém backlogs de clientes (fonte da verdade: backlog.json).

Comandos principais
  novo         cria a pasta do cliente a partir de um modelo (marketing | site | weeks)
  listar       mostra seções e itens com status
  status       muda o status de um ou mais itens
  item         adiciona um item a uma seção
  editar       altera campos de um item (merge de JSON)
  remover      remove um item
  secao        adiciona uma seção (ou a próxima semana, com --semana)
  escopo       adiciona/atualiza entrega do escopo
  acesso       adiciona/atualiza acesso de plataforma
  gerar        gera .pptx (+ .pdf) a partir do JSON
  logo         define a logo do cliente (tela 1) ou a logo/ícone da agência (tela 2)
  icones       busca e baixa um ícone para cada item/seção (palavra-chave em icone_busca)
  icone        troca o ícone de um item: arquivo, link (ex.: Flaticon) ou nova busca
  sincronizar  lê status alterados à mão no .pptx e grava no JSON

Rode `python3 backlog.py <comando> -h` para ver as opções de cada um.
"""
import argparse
import copy
import datetime as dt
import html
import json
import os
import re
import shutil
import subprocess
import sys
import unicodedata
import zipfile

AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.dirname(AQUI)
TEMPLATES = os.path.join(RAIZ, "templates")
with open(os.path.join(AQUI, "status.json"), encoding="utf-8") as f:
    STATUS = json.load(f)

TIPOS_ITEM = ["tarefa", "informacao", "roteiro", "narrativa", "link", "ajuste_site", "metricas", "lista", "reuniao"]


# ---------------------------------------------------------------- util
def hoje():
    return dt.date.today().isoformat()


def norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def resolver_status(txt):
    """Aceita chave (a_fazer), rótulo (A fazer) ou apelidos (feito, ok, pendente...)."""
    n = norm(txt)
    if not n:
        return None
    for k, v in STATUS.items():
        if n in (norm(k), norm(v["rotulo"])):
            return k
    apelidos = {
        "feito": "concluido", "ok": "concluido", "pronto": "concluido", "aprovado": "concluido", "concluida": "concluido",
        "validar": "validar", "feito validar": "validar", "em validacao": "validar", "para validar": "validar",
        "fazer": "a_fazer", "todo": "a_fazer", "pendente": "a_fazer", "em andamento": "a_fazer",
        "aguardando cliente": "aguardando", "esperando": "aguardando", "bloqueado": "aguardando",
        "falar": "apresentar", "atencao": "apresentar", "apresentar atencao": "apresentar", "reuniao": "apresentar",
        "info": "informacao", "informacoes": "informacao",
    }
    return apelidos.get(n)


def slug(s):
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Za-z0-9]+", "-", s).strip("-")


def carregar(caminho):
    caminho = achar_json(caminho)
    with open(caminho, encoding="utf-8") as f:
        return caminho, json.load(f)


def achar_json(caminho):
    if os.path.isdir(caminho):
        caminho = os.path.join(caminho, "backlog.json")
    if not os.path.exists(caminho):
        sys.exit(f"Não encontrei {caminho}")
    return caminho


def salvar(caminho, b, acao=None):
    if acao:
        b.setdefault("historico", []).append({"data": hoje(), "acao": acao})
        b["historico"] = b["historico"][-200:]
    b["atualizado_em"] = hoje()
    tmp = caminho + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(b, f, ensure_ascii=False, indent=2)
        f.write("\n")
    os.replace(tmp, caminho)


def todos_itens(b):
    for s in b.get("secoes", []):
        for it in s.get("itens", []):
            yield s, it


def achar_item(b, iid):
    for s, it in todos_itens(b):
        if it.get("id") == iid:
            return s, it
    sys.exit(f"Item {iid} não existe. Use `listar` para ver os ids.")


def achar_secao(b, ref):
    secs = b.get("secoes", [])
    if ref is None:
        if not secs:
            sys.exit("Backlog sem seções. Crie uma com `secao`.")
        return secs[-1]
    for s in secs:
        if s["id"] == ref:
            return s
    alvo = norm(ref)
    cands = [s for s in secs if alvo in norm(s["titulo"])]
    if len(cands) == 1:
        return cands[0]
    if ref.isdigit() and 1 <= int(ref) <= len(secs):
        return secs[int(ref) - 1]
    sys.exit(f"Seção '{ref}' não encontrada (ou ambígua). Seções: " + ", ".join(f"{s['id']}={s['titulo']}" for s in secs))


def proximo_id(b, prefixo="i"):
    n = 0
    for _, it in todos_itens(b):
        m = re.match(rf"{prefixo}(\d+)$", it.get("id", ""))
        if m:
            n = max(n, int(m.group(1)))
    return f"{prefixo}{n + 1:03d}"


def proximo_sid(b):
    n = 0
    for s in b.get("secoes", []):
        m = re.match(r"s(\d+)$", s.get("id", ""))
        if m:
            n = max(n, int(m.group(1)))
    return f"s{n + 1:02d}"


def renumerar(b):
    """Garante ids únicos em seções e itens (usado ao criar a partir de modelo)."""
    vistos, n = set(), 0
    for i, s in enumerate(b.get("secoes", []), 1):
        s["id"] = f"s{i:02d}"
        for it in s.get("itens", []):
            n += 1
            it["id"] = f"i{n:03d}"
            vistos.add(it["id"])


MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]


def periodo_semana(inicio, n):
    d0 = dt.date.fromisoformat(inicio)
    seg = d0 - dt.timedelta(days=d0.weekday()) + dt.timedelta(weeks=n - 1)
    sex = seg + dt.timedelta(days=4)
    if seg.month == sex.month:
        return f"{seg.day:02d} a {sex.day:02d} de {MESES[sex.month - 1]} de {sex.year}"
    return f"{seg.day:02d} de {MESES[seg.month - 1]} a {sex.day:02d} de {MESES[sex.month - 1]} de {sex.year}"


def parse_json_arg(s):
    if not s:
        return {}
    if os.path.exists(s):
        with open(s, encoding="utf-8") as f:
            return json.load(f)
    try:
        return json.loads(s)
    except json.JSONDecodeError as e:
        sys.exit(f"--json inválido: {e}")


# ---------------------------------------------------------------- comandos
def cmd_novo(a):
    modelo = os.path.join(TEMPLATES, f"{a.tipo}.json")
    if not os.path.exists(modelo):
        sys.exit(f"Modelo {a.tipo} não existe em {TEMPLATES}")
    with open(modelo, encoding="utf-8") as f:
        b = json.load(f)
    inicio = a.inicio or hoje()
    cli = b.setdefault("cliente", {})
    cli.update({k: v for k, v in {
        "codigo": a.codigo, "nome": a.nome, "tipo": a.tipo, "segmento": a.segmento,
        "oferta": a.oferta, "responsavel": a.responsavel, "inicio": inicio, "site": a.site,
        "cor": (a.cor or "").lstrip("#") or None,
    }.items() if v})
    # semanas com datas reais
    for s in b.get("secoes", []):
        m = re.match(r"Semana (\d+)", s.get("titulo", ""))
        if m and not s.get("periodo"):
            s["periodo"] = periodo_semana(inicio, int(m.group(1)))
    renumerar(b)
    for _, it in todos_itens(b):
        it["atualizado_em"] = hoje()
    b["historico"] = [{"data": hoje(), "acao": f"Backlog criado a partir do modelo '{a.tipo}'"}]

    pasta = a.pasta or os.path.join(os.getcwd(), "clientes")
    nome_pasta = slug(f"{a.codigo}-{a.nome}" if a.codigo else a.nome)
    destino = os.path.join(pasta, nome_pasta)
    if os.path.exists(os.path.join(destino, "backlog.json")) and not a.forcar:
        sys.exit(f"Já existe {destino}/backlog.json (use --forcar para sobrescrever)")
    os.makedirs(os.path.join(destino, "imagens"), exist_ok=True)
    caminho = os.path.join(destino, "backlog.json")
    salvar(caminho, b)
    if a.logo:
        cmd_logo(argparse.Namespace(backlog=caminho, arquivo=a.logo, de="cliente", fundo=None))
    print(caminho)


def cmd_listar(a):
    _, b = carregar(a.backlog)
    filtro = resolver_status(a.status) if a.status else None
    cli = b.get("cliente", {})
    total = [it for _, it in todos_itens(b)]
    acion = [i for i in total if i["status"] != "informacao"]
    pct = round(100 * sum(i["status"] == "concluido" for i in acion) / len(acion)) if acion else 0
    print(f"{cli.get('codigo', '')} {cli.get('nome', '')} · {cli.get('tipo', '')} · {len(total)} itens · {pct}% concluído")
    for s in b.get("secoes", []):
        its = [i for i in s.get("itens", []) if not filtro or i["status"] == filtro]
        if filtro and not its:
            continue
        print(f"\n[{s['id']}] {s['titulo']}" + (f"  ({s['periodo']})" if s.get("periodo") else ""))
        for it in its:
            extra = []
            if it.get("responsavel"):
                extra.append(it["responsavel"])
            if it.get("prazo"):
                extra.append("prazo " + it["prazo"])
            print(f"  {it['id']}  {STATUS[it['status']]['rotulo']:<15} {it['titulo']}" + (f"  — {', '.join(extra)}" if extra else ""))


def cmd_status(a):
    caminho, b = carregar(a.backlog)
    novo = resolver_status(a.novo_status)
    if not novo:
        sys.exit(f"Status '{a.novo_status}' inválido. Use: " + ", ".join(f"{k} ({v['rotulo']})" for k, v in STATUS.items()))
    msgs = []
    for iid in a.ids:
        _, it = achar_item(b, iid)
        antigo = it["status"]
        it["status"] = novo
        it["atualizado_em"] = hoje()
        if a.nota:
            it["notas"] = (it.get("notas", "") + f"\n[{hoje()}] {a.nota}").strip()
        msgs.append(f"{iid} '{it['titulo']}': {STATUS[antigo]['rotulo']} → {STATUS[novo]['rotulo']}")
    salvar(caminho, b, "; ".join(msgs))
    print("\n".join(msgs))


def cmd_item(a):
    caminho, b = carregar(a.backlog)
    s = achar_secao(b, a.secao)
    st = resolver_status(a.status or "a_fazer")
    if not st:
        sys.exit(f"Status '{a.status}' inválido")
    it = {"id": proximo_id(b), "tipo": a.tipo, "titulo": a.titulo, "status": st}
    for campo in ("descricao", "responsavel", "prazo", "url", "imagem", "notas", "direcao"):
        v = getattr(a, campo, None)
        if v:
            it[campo] = v
    if a.link:
        it["link"] = a.link if len(a.link) > 1 else a.link[0]
    if a.bullet:
        it["itens"] = a.bullet
    it.update(parse_json_arg(a.json))
    it["atualizado_em"] = hoje()
    if a.posicao is not None:
        s.setdefault("itens", []).insert(a.posicao, it)
    else:
        s.setdefault("itens", []).append(it)
    salvar(caminho, b, f"Novo item {it['id']} em '{s['titulo']}': {it['titulo']}")
    print(it["id"])


def cmd_editar(a):
    caminho, b = carregar(a.backlog)
    _, it = achar_item(b, a.id)
    dados = parse_json_arg(a.json)
    for k in ("titulo", "descricao", "responsavel", "prazo", "url", "imagem", "notas", "tipo"):
        v = getattr(a, k, None)
        if v is not None:
            dados[k] = v
    if "status" in dados:
        dados["status"] = resolver_status(dados["status"]) or sys.exit("status inválido")
    if a.mover:
        s_old, _ = achar_item(b, a.id)
        s_new = achar_secao(b, a.mover)
        s_old["itens"].remove(it)
        s_new.setdefault("itens", []).append(it)
    it.update(dados)
    it["atualizado_em"] = hoje()
    salvar(caminho, b, f"Item {a.id} editado: {', '.join(dados) or 'movido'}")
    print(json.dumps(it, ensure_ascii=False, indent=2))


def cmd_remover(a):
    caminho, b = carregar(a.backlog)
    s, it = achar_item(b, a.id)
    s["itens"].remove(it)
    salvar(caminho, b, f"Item {a.id} removido: {it['titulo']}")
    print(f"removido {a.id}")


def cmd_secao(a):
    caminho, b = carregar(a.backlog)
    secs = b.setdefault("secoes", [])
    if a.semana:
        nums = [int(m.group(1)) for s in secs for m in [re.match(r"Semana (\d+)", s["titulo"])] if m]
        n = (max(nums) + 1) if nums else 1
        titulo = f"Semana {n}"
        periodo = periodo_semana(b["cliente"].get("inicio", hoje()), n)
    else:
        if not a.titulo:
            sys.exit("Informe --titulo ou --semana")
        titulo, periodo = a.titulo, a.periodo
    s = {"id": proximo_sid(b), "titulo": titulo, "itens": []}
    if periodo:
        s["periodo"] = periodo
    if a.subtitulo:
        s["subtitulo"] = a.subtitulo
    secs.append(s)
    salvar(caminho, b, f"Nova seção {s['id']}: {titulo}")
    print(s["id"], titulo, periodo or "")


def cmd_escopo(a):
    caminho, b = carregar(a.backlog)
    esc = b.setdefault("escopo", [])
    st = resolver_status(a.status or "a_fazer")
    for e in esc:
        if norm(e["entrega"]) == norm(a.entrega):
            e["status"] = st
            break
    else:
        esc.append({"entrega": a.entrega, "status": st})
    salvar(caminho, b, f"Escopo: {a.entrega} → {STATUS[st]['rotulo']}")
    print("ok")


def cmd_acesso(a):
    caminho, b = carregar(a.backlog)
    ac = b.setdefault("acessos", [])
    for x in ac:
        if norm(x["plataforma"]) == norm(a.plataforma):
            x["status"] = a.status
            if a.obs is not None:
                x["obs"] = a.obs
            break
    else:
        x = {"plataforma": a.plataforma, "status": a.status}
        if a.obs:
            x["obs"] = a.obs
        ac.append(x)
    salvar(caminho, b, f"Acesso {a.plataforma}: {a.status}")
    print("ok")


def fundo_para_logo(arq):
    """Sugere fundo da tela de logo: escuro se a logo for clara (ex.: branca em PNG transparente)."""
    try:
        from PIL import Image
    except ImportError:
        return None
    try:
        im = Image.open(arq).convert("RGBA")
        im.thumbnail((200, 200))
        dados = im.get_flattened_data() if hasattr(im, "get_flattened_data") else im.getdata()
        px = [p for p in dados if p[3] > 128]
        if not px:
            return None
        # fundo opaco nos cantos: o logo já tem fundo próprio → usa a cor do canto
        canto = im.getpixel((0, 0))
        if canto[3] > 250:
            return "%02X%02X%02X" % canto[:3]
        lum = sum(0.299 * r + 0.587 * g + 0.114 * b for r, g, b, _ in px) / len(px) / 255
        return "0E0E10" if lum > 0.75 else "FFFFFF"
    except Exception:
        return None


def cmd_logo(a):
    caminho, b = carregar(a.backlog)
    pasta = os.path.dirname(caminho)
    if not os.path.exists(a.arquivo):
        sys.exit(f"Arquivo {a.arquivo} não encontrado")
    ext = os.path.splitext(a.arquivo)[1].lower()
    if ext not in (".png", ".jpg", ".jpeg", ".gif"):
        sys.exit("Use PNG (de preferência com fundo transparente) ou JPG. SVG: exporte para PNG antes.")
    alvo_nome = {"cliente": "logo-cliente", "agencia": "logo-agencia", "icone": "icone-agencia"}[a.de] + ext
    os.makedirs(os.path.join(pasta, "imagens"), exist_ok=True)
    destino = os.path.join(pasta, "imagens", alvo_nome)
    if os.path.abspath(a.arquivo) != os.path.abspath(destino):
        shutil.copyfile(a.arquivo, destino)
    rel = f"imagens/{alvo_nome}"
    if a.de == "cliente":
        b.setdefault("cliente", {})["logo"] = rel
        fundo = (a.fundo or "").lstrip("#").upper() or fundo_para_logo(destino) or "FFFFFF"
        b["cliente"]["logo_fundo"] = fundo
        msg = f"Logo do cliente definida ({rel}, fundo {fundo})"
    else:
        b.setdefault("agencia", {})["logo" if a.de == "agencia" else "icone"] = rel
        msg = f"{'Logo' if a.de == 'agencia' else 'Ícone'} da agência definido ({rel})"
    salvar(caminho, b, msg)
    print(msg)


def soffice_bin():
    for n in ("soffice", "libreoffice"):
        p = shutil.which(n)
        if p:
            return p
    for p in ("/Applications/LibreOffice.app/Contents/MacOS/soffice", r"C:\Program Files\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return None


def garantir_node():
    if not all(os.path.isdir(os.path.join(AQUI, "node_modules", m)) for m in ("pptxgenjs", "@resvg/resvg-js")):
        print("Instalando pptxgenjs (primeira execução)…", file=sys.stderr)
        subprocess.run(["npm", "install", "--silent", "--prefix", AQUI], check=True)


def cmd_icones(a):
    caminho = achar_json(a.backlog)
    garantir_node()
    args = ["node", os.path.join(AQUI, "icones.js"), caminho]
    if a.forcar:
        args.append("--forcar")
    if a.ids:
        args += ["--ids", a.ids]
    r = subprocess.run(args, capture_output=True, text=True, timeout=900)
    if r.returncode != 0:
        sys.exit(r.stderr or r.stdout)
    res = json.loads(r.stdout.strip().splitlines()[-1])
    ok = [x for x in res if x["status"] == "ok"]
    falhas = [x for x in res if x["status"] in ("nao_encontrado", "erro")]
    for x in ok:
        print(f"{x['id']}: {x['icone']}  (busca: {x['termo']})")
    for x in falhas:
        print(f"{x['id']}: SEM ÍCONE — {x.get('erro') or 'nada para ' + ' | '.join(x.get('termos', []))}")
    print(f"{len(ok)} baixados, {sum(x['status'] == 'ja_tinha' for x in res)} já tinham, {len(falhas)} sem ícone")
    if ok:
        _, b = carregar(caminho)
        salvar(caminho, b, f"Ícones atualizados: {len(ok)}")


def cmd_icone(a):
    caminho, b = carregar(a.backlog)
    pasta = os.path.dirname(caminho)
    alvo = next((s for s in b.get("secoes", []) if s["id"] == a.id), None) or achar_item(b, a.id)[1]
    if a.busca:
        alvo["icone_busca"] = a.busca
        salvar(caminho, b)
        return cmd_icones(argparse.Namespace(backlog=caminho, forcar=True, ids=a.id))
    os.makedirs(os.path.join(pasta, "imagens", "icones"), exist_ok=True)
    if a.url:
        import urllib.request
        ext = os.path.splitext(a.url.split("?")[0])[1].lower() or ".png"
        if ext not in (".png", ".jpg", ".jpeg", ".gif"):
            sys.exit("O link precisa ser de uma imagem PNG/JPG (no Flaticon: botão de download PNG, ou clique direito na imagem > copiar endereço).")
        destino = os.path.join(pasta, "imagens", "icones", a.id + ext)
        req = urllib.request.Request(a.url, headers={"User-Agent": "Mozilla/5.0 (backlog-cliente)"})
        with urllib.request.urlopen(req, timeout=30) as r, open(destino, "wb") as f:
            f.write(r.read())
        credito = a.credito or ("Flaticon (flaticon.com)" if "flaticon" in a.url else a.url.split("/")[2])
    elif a.arquivo:
        if not os.path.exists(a.arquivo):
            sys.exit(f"Arquivo {a.arquivo} não encontrado")
        ext = os.path.splitext(a.arquivo)[1].lower()
        if ext not in (".png", ".jpg", ".jpeg", ".gif"):
            sys.exit("Use PNG ou JPG (SVG: exporte para PNG).")
        destino = os.path.join(pasta, "imagens", "icones", a.id + ext)
        shutil.copyfile(a.arquivo, destino)
        credito = a.credito
    else:
        sys.exit("Informe --arquivo, --url ou --busca")
    for k in ("icone_fonte", "icone_credito"):
        alvo.pop(k, None)
    alvo["icone"] = os.path.relpath(destino, pasta)
    if credito:
        alvo["icone_credito"] = credito
    salvar(caminho, b, f"Ícone de {a.id} trocado")
    print(alvo["icone"])


def cmd_gerar(a):
    caminho = achar_json(a.backlog)
    garantir_node()
    args = ["node", os.path.join(AQUI, "gerar_pptx.js"), caminho]
    if a.saida:
        args.append(a.saida)
    r = subprocess.run(args, capture_output=True, text=True)
    if r.returncode != 0:
        sys.exit(r.stderr or r.stdout)
    pptx = r.stdout.strip().splitlines()[-1]
    print("PPTX:", pptx)
    if a.sem_pdf:
        return
    so = soffice_bin()
    if not so:
        print("LibreOffice não encontrado: PDF não gerado (instale libreoffice).", file=sys.stderr)
        return
    outdir = os.path.dirname(pptx)
    perfil = os.path.join(os.path.expanduser("~"), ".cache", "backlog-cliente-lo")
    r = subprocess.run([so, f"-env:UserInstallation=file://{perfil}", "--headless", "--convert-to", "pdf", "--outdir", outdir, pptx],
                       capture_output=True, text=True, timeout=600)
    pdf = os.path.splitext(pptx)[0] + ".pdf"
    if os.path.exists(pdf):
        print("PDF: ", pdf)
    else:
        print("Falha ao gerar PDF:\n" + r.stderr, file=sys.stderr)


def _texto_shape(xml):
    paras = []
    for p in re.findall(r"<a:p>.*?</a:p>|<a:p .*?</a:p>", xml, re.S):
        t = "".join(re.findall(r"<a:t>(.*?)</a:t>", p, re.S))
        if t.strip():
            paras.append(html.unescape(t).strip())
    return "\n".join(paras)


def cmd_sincronizar(a):
    caminho, b = carregar(a.backlog)
    z = zipfile.ZipFile(a.pptx)
    nomes = sorted((n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)),
                   key=lambda n: int(re.findall(r"\d+", n)[0]))
    mudancas, avisos, novos = [], [], []
    for n in nomes:
        xml = z.read(n).decode("utf-8")
        shapes = re.findall(r"<p:sp>.*?</p:sp>", xml, re.S)
        marcado = False
        for sp in shapes:
            m = re.search(r'<p:cNvPr [^>]*name="([^"]*)"', sp)
            if not m:
                continue
            nome = html.unescape(m.group(1))
            if nome.startswith("vk-slide|"):
                marcado = True
            if nome.startswith("status|"):
                iid = nome.split("|", 1)[1]
                txt = _texto_shape(sp)
                st = resolver_status(txt)
                if not st:
                    avisos.append(f"{n}: status '{txt}' do item {iid} não reconhecido")
                    continue
                try:
                    _, it = next((s, i) for s, i in todos_itens(b) if i["id"] == iid)
                except StopIteration:
                    avisos.append(f"{n}: item {iid} não existe mais no JSON")
                    continue
                if it["status"] != st:
                    mudancas.append((it, st))
        if not marcado:
            texto = "\n".join(t for t in (_texto_shape(sp) for sp in shapes) if t)
            novos.append((n, texto))
    for it, st in mudancas:
        print(f"{it['id']} '{it['titulo']}': {STATUS[it['status']]['rotulo']} → {STATUS[st]['rotulo']}")
    for w in avisos:
        print("AVISO:", w)
    for n, t in novos:
        print(f"\nSLIDE ADICIONADO À MÃO ({n}) — não está no JSON:\n{t or '(sem texto)'}")
    if not mudancas:
        print("Nenhuma mudança de status encontrada.")
        return
    if a.simular:
        print("(simulação: nada gravado)")
        return
    for it, st in mudancas:
        it["status"] = st
        it["atualizado_em"] = hoje()
    salvar(caminho, b, f"Sincronizado do PowerPoint: {len(mudancas)} status atualizados")
    print(f"{len(mudancas)} item(ns) atualizados no JSON.")


# ---------------------------------------------------------------- CLI
def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sp = p.add_subparsers(dest="cmd", required=True)

    x = sp.add_parser("novo", help="cria backlog de cliente novo")
    x.add_argument("--nome", required=True)
    x.add_argument("--tipo", required=True, choices=["marketing", "site", "weeks"])
    x.add_argument("--codigo", help="ex.: C022")
    x.add_argument("--segmento")
    x.add_argument("--oferta")
    x.add_argument("--responsavel")
    x.add_argument("--site")
    x.add_argument("--cor", help="cor de destaque em hex (ex.: FF7A1A)")
    x.add_argument("--logo", help="arquivo PNG/JPG da logo do cliente (tela 1)")
    x.add_argument("--inicio", help="AAAA-MM-DD (padrão: hoje)")
    x.add_argument("--pasta", help="pasta onde criar (padrão: ./clientes)")
    x.add_argument("--forcar", action="store_true")
    x.set_defaults(f=cmd_novo)

    x = sp.add_parser("listar", help="lista itens")
    x.add_argument("backlog")
    x.add_argument("--status")
    x.set_defaults(f=cmd_listar)

    x = sp.add_parser("status", help="muda status: status <backlog> <status> <id> [<id>...]")
    x.add_argument("backlog")
    x.add_argument("novo_status")
    x.add_argument("ids", nargs="+")
    x.add_argument("--nota")
    x.set_defaults(f=cmd_status)

    x = sp.add_parser("item", help="adiciona item")
    x.add_argument("backlog")
    x.add_argument("--secao", help="id (s03), número (3) ou parte do título; padrão: última")
    x.add_argument("--titulo", required=True)
    x.add_argument("--tipo", default="tarefa", choices=TIPOS_ITEM)
    x.add_argument("--status")
    x.add_argument("--descricao")
    x.add_argument("--bullet", action="append", help="repita para vários tópicos")
    x.add_argument("--link", action="append")
    x.add_argument("--url", help="(ajuste_site) URL da página")
    x.add_argument("--responsavel")
    x.add_argument("--prazo")
    x.add_argument("--imagem", help="caminho relativo à pasta do cliente")
    x.add_argument("--direcao", help="(roteiro) direção de gravação")
    x.add_argument("--notas")
    x.add_argument("--posicao", type=int)
    x.add_argument("--json", help="JSON (ou arquivo .json) com campos extras: cenas, blocos, kpis, ajustes…")
    x.set_defaults(f=cmd_item)

    x = sp.add_parser("editar", help="edita item")
    x.add_argument("backlog")
    x.add_argument("id")
    for k in ("titulo", "descricao", "responsavel", "prazo", "url", "imagem", "notas", "tipo"):
        x.add_argument(f"--{k}")
    x.add_argument("--mover", help="seção de destino")
    x.add_argument("--json")
    x.set_defaults(f=cmd_editar)

    x = sp.add_parser("remover", help="remove item")
    x.add_argument("backlog")
    x.add_argument("id")
    x.set_defaults(f=cmd_remover)

    x = sp.add_parser("secao", help="adiciona seção")
    x.add_argument("backlog")
    x.add_argument("--titulo")
    x.add_argument("--periodo")
    x.add_argument("--subtitulo")
    x.add_argument("--semana", action="store_true", help="cria a próxima 'Semana N' com datas")
    x.set_defaults(f=cmd_secao)

    x = sp.add_parser("escopo", help="adiciona/atualiza entrega do escopo")
    x.add_argument("backlog")
    x.add_argument("entrega")
    x.add_argument("--status")
    x.set_defaults(f=cmd_escopo)

    x = sp.add_parser("acesso", help="adiciona/atualiza acesso (sem senha!)")
    x.add_argument("backlog")
    x.add_argument("plataforma")
    x.add_argument("--status", default="pendente", choices=["ok", "pendente", "nao_se_aplica"])
    x.add_argument("--obs")
    x.set_defaults(f=cmd_acesso)

    x = sp.add_parser("logo", help="define logo do cliente (tela 1) ou logo/ícone da agência (tela 2)")
    x.add_argument("backlog")
    x.add_argument("arquivo", help="PNG/JPG")
    x.add_argument("--de", choices=["cliente", "agencia", "icone"], default="cliente")
    x.add_argument("--fundo", help="cor de fundo da tela do logo do cliente (hex); padrão: automático")
    x.set_defaults(f=cmd_logo)

    x = sp.add_parser("icones", help="busca e baixa ícones para todos os itens/seções sem ícone")
    x.add_argument("backlog")
    x.add_argument("--forcar", action="store_true", help="rebusca mesmo quem já tem ícone")
    x.add_argument("--ids", help="só estes ids, separados por vírgula (ex.: i003,s02)")
    x.set_defaults(f=cmd_icones)

    x = sp.add_parser("icone", help="troca o ícone/imagem de um item ou seção")
    x.add_argument("backlog")
    x.add_argument("id")
    g = x.add_mutually_exclusive_group(required=True)
    g.add_argument("--arquivo", help="PNG/JPG local (ex.: baixado do Flaticon)")
    g.add_argument("--url", help="link direto de uma imagem PNG/JPG (ex.: cdn-icons-png.flaticon.com/...)")
    g.add_argument("--busca", help="novas palavras-chave em inglês, alternativas com | (ex.: 'handshake|deal')")
    x.add_argument("--credito", help="atribuição (ex.: 'Freepik - Flaticon')")
    x.set_defaults(f=cmd_icone)

    x = sp.add_parser("gerar", help="gera .pptx e .pdf")
    x.add_argument("backlog")
    x.add_argument("--saida")
    x.add_argument("--sem-pdf", action="store_true")
    x.set_defaults(f=cmd_gerar)

    x = sp.add_parser("sincronizar", help="lê status editados no .pptx")
    x.add_argument("backlog")
    x.add_argument("pptx")
    x.add_argument("--simular", action="store_true")
    x.set_defaults(f=cmd_sincronizar)

    a = p.parse_args()
    a.f(a)


if __name__ == "__main__":
    main()
