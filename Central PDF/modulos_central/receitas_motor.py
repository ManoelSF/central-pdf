# -*- coding: utf-8 -*-
"""Motor das RECEITAS: aplica uma sequência de passos (remover, girar, numerar, reduzir, dividir…) a um PDF.
Sem tela: a aba "Receitas e Lote" usa este módulo, e dá para testar sozinho.

Um passo é um dict {"tipo": "remover", "params": {...}}; uma receita é {"nome", "sufixo", "passos": [...]}.
"""
import datetime
import os
import re
import unicodedata

import fitz

import mesa_visual as mv

# ── campos de cada tipo de passo (a tela monta o formulário a partir daqui) ───────────────────────
SELETOR = [
    {"k": "paginas", "rot": "Páginas", "tipo": "texto", "pad": "",
     "ajuda": "ex.: 1, 3-5, 8- (da 8 até o fim), -1 ou ultima (a última)"},
    {"k": "paridade", "rot": "Somar também as", "tipo": "opcoes", "pad": "",
     "opcoes": [("", "(nenhuma)"), ("impares", "páginas ímpares"), ("pares", "páginas pares")]},
    {"k": "textos", "rot": "Páginas que contêm o texto", "tipo": "multi", "pad": "",
     "ajuda": "um texto por linha; ignora maiúsculas e acentos"},
    {"k": "brancas", "rot": "Páginas em branco (sem texto e sem imagem)", "tipo": "bool", "pad": False},
]
POSICOES = [("sup_dir", "canto superior direito"), ("sup_esq", "canto superior esquerdo"), ("sup_centro", "topo, centralizado"),
            ("inf_dir", "canto inferior direito"), ("inf_esq", "canto inferior esquerdo"), ("inf_centro", "rodapé, centralizado")]

TIPOS = {
    "remover": {"rot": "🗑 Remover páginas", "grupo": "Páginas", "vazio": "nenhuma", "campos": SELETOR,
                "desc": "Tira do documento as páginas escolhidas (os critérios marcados se somam)."},
    "manter": {"rot": "✔ Manter só as páginas", "grupo": "Páginas", "vazio": "nenhuma", "campos": SELETOR,
               "desc": "Fica apenas com as páginas escolhidas; o resto sai."},
    "reordenar": {"rot": "↕ Reordenar", "grupo": "Páginas", "vazio": "nenhuma", "campos": [
        {"k": "ordem", "rot": "Nova ordem", "tipo": "texto", "pad": "", "ajuda": "ex.: 3, 1, 2, 4-  (a 3ª vira a 1ª…)"},
        {"k": "descartar", "rot": "Descartar as páginas que não citei", "tipo": "bool", "pad": False}],
        "desc": "Muda a ordem das páginas. As que você não citar vão para o fim (ou são descartadas)."},
    "inverter": {"rot": "⇅ Inverter a ordem", "grupo": "Páginas", "vazio": "nenhuma", "campos": [],
                 "desc": "A última página vira a primeira, e assim por diante."},
    "duplicar": {"rot": "✕ Multiplicar páginas", "grupo": "Páginas", "vazio": "todas", "campos": [
        {"k": "vezes", "rot": "Quantas vezes (no total)", "tipo": "num", "pad": 2, "min": 2, "max": 50}] + SELETOR,
        "desc": "Repete cada página escolhida (sem critério = todas)."},
    "girar": {"rot": "⟳ Girar páginas", "grupo": "Páginas", "vazio": "todas", "campos": [
        {"k": "graus", "rot": "Girar", "tipo": "opcoes", "pad": "90",
         "opcoes": [("90", "90° horário"), ("-90", "90° anti-horário"), ("180", "180°")]}] + SELETOR,
        "desc": "Gira as páginas escolhidas (sem critério = todas)."},
    "branca": {"rot": "⬜ Inserir página em branco", "grupo": "Páginas", "vazio": "nenhuma", "campos": [
        {"k": "onde", "rot": "Colocar", "tipo": "opcoes", "pad": "depois", "opcoes": [("depois", "depois"), ("antes", "antes")]},
        {"k": "qtd", "rot": "Quantas", "tipo": "num", "pad": 1, "min": 1, "max": 10}] + SELETOR,
        "desc": "Coloca páginas em branco antes/depois das páginas escolhidas."},
    "branca_impar": {"rot": "⬜ Completar com branca se ímpar", "grupo": "Páginas", "vazio": "nenhuma", "campos": [],
                     "desc": "Se o total de páginas for ímpar, acrescenta uma em branco no fim (bom para frente e verso)."},
    "numerar": {"rot": "№ Numerar folhas", "grupo": "Escrever nas páginas", "vazio": "todas", "campos": [
        {"k": "formato", "rot": "Texto", "tipo": "texto", "pad": "fls. {n}", "ajuda": "{n} = número, {total} = total de páginas"},
        {"k": "inicio", "rot": "Começar em", "tipo": "num", "pad": 1, "min": 0, "max": 99999},
        {"k": "posicao", "rot": "Posição", "tipo": "opcoes", "pad": "sup_dir", "opcoes": POSICOES},
        {"k": "tamanho", "rot": "Tamanho", "tipo": "num", "pad": 11, "min": 6, "max": 48},
        {"k": "cor", "rot": "Cor", "tipo": "cor", "pad": "#000000"}] + SELETOR,
        "desc": "Escreve o número em cada página (a contagem segue a ordem do documento)."},
    "carimbo": {"rot": "🏷 Carimbo / texto", "grupo": "Escrever nas páginas", "vazio": "todas", "campos": [
        {"k": "texto", "rot": "Texto", "tipo": "multi", "pad": "CÓPIA CONFERIDA", "ajuda": "{DATA} = data de hoje"},
        {"k": "posicao", "rot": "Posição", "tipo": "opcoes", "pad": "sup_esq", "opcoes": POSICOES},
        {"k": "tamanho", "rot": "Tamanho", "tipo": "num", "pad": 14, "min": 6, "max": 72},
        {"k": "cor", "rot": "Cor", "tipo": "cor", "pad": "#b91c1c"},
        {"k": "caixa", "rot": "Dentro de uma caixa (carimbo)", "tipo": "bool", "pad": True}] + SELETOR,
        "desc": "Escreve um texto/carimbo nas páginas escolhidas (sem critério = todas)."},
    "reduzir": {"rot": "📉 Reduzir o tamanho", "grupo": "Arquivo", "vazio": "nenhuma", "campos": [
        {"k": "dpi", "rot": "Resolução das imagens (dpi)", "tipo": "num", "pad": 150, "min": 50, "max": 600},
        {"k": "qualidade", "rot": "Qualidade JPEG (%)", "tipo": "num", "pad": 70, "min": 20, "max": 100}],
        "desc": "Recomprime as imagens (e limpa o PDF) para diminuir o arquivo."},
    "dividir": {"rot": "✂ Dividir em partes", "grupo": "Arquivo", "vazio": "nenhuma", "campos": [
        {"k": "modo", "rot": "Dividir", "tipo": "opcoes", "pad": "n",
         "opcoes": [("n", "a cada N páginas"), ("cortes", "depois das páginas…"), ("mb", "por limite de tamanho (MB)")]},
        {"k": "n", "rot": "N páginas por parte", "tipo": "num", "pad": 10, "min": 1, "max": 5000},
        {"k": "cortes", "rot": "Cortar depois das páginas", "tipo": "texto", "pad": "", "ajuda": "ex.: 3, 7, 12"},
        {"k": "mb", "rot": "Limite por parte (MB)", "tipo": "num", "pad": 5, "min": 1, "max": 500}],
        "desc": "Gera vários arquivos. Precisa ser o ÚLTIMO passo da receita."},
}


def params_padrao(tipo):
    return {c["k"]: c.get("pad", "") for c in TIPOS[tipo]["campos"]}


def novo_passo(tipo):
    return {"tipo": tipo, "params": params_padrao(tipo)}


def _sem_acento(t):
    return "".join(c for c in unicodedata.normalize("NFD", str(t)) if unicodedata.category(c) != "Mn").lower()


def resumo(passo):
    """Frase curta do passo, para a lista da tela."""
    t, p = passo["tipo"], passo.get("params", {})
    info = TIPOS.get(t)
    if not info:
        return f"(passo desconhecido: {t})"
    partes = []
    if any(c["k"] == "paginas" for c in info["campos"]):
        crit = []
        if str(p.get("paginas", "")).strip():
            crit.append("págs. " + str(p["paginas"]).strip())
        if p.get("paridade"):
            crit.append("ímpares" if p["paridade"] == "impares" else "pares")
        if str(p.get("textos", "")).strip():
            crit.append("com “" + str(p["textos"]).strip().splitlines()[0][:20] + "…”")
        if p.get("brancas"):
            crit.append("em branco")
        partes.append(" + ".join(crit) if crit else ("todas" if info["vazio"] == "todas" else "(nenhuma escolhida)"))
    if t == "girar":
        partes.insert(0, f"{p.get('graus', '90')}°")
    elif t == "duplicar":
        partes.insert(0, f"{p.get('vezes', 2)}×")
    elif t == "branca":
        partes.insert(0, f"{p.get('qtd', 1)} {p.get('onde', 'depois')}")
    elif t == "numerar":
        partes.insert(0, f"“{p.get('formato', 'fls. {n}')}” a partir de {p.get('inicio', 1)}")
    elif t == "carimbo":
        partes.insert(0, "“" + str(p.get("texto", "")).splitlines()[0][:24] + "”" if str(p.get("texto", "")).strip() else "(sem texto)")
    elif t == "reordenar":
        partes.append(f"ordem {p.get('ordem', '')}" + (" (descarta o resto)" if p.get("descartar") else ""))
    elif t == "reduzir":
        partes.append(f"{p.get('dpi', 150)} dpi · JPEG {p.get('qualidade', 70)}%")
    elif t == "dividir":
        m = p.get("modo", "n")
        partes.append({"n": f"a cada {p.get('n', 10)} págs.", "cortes": f"depois de {p.get('cortes', '')}",
                       "mb": f"até {p.get('mb', 5)} MB"}.get(m, m))
    return info["rot"] + ((": " + " · ".join(x for x in partes if x)) if partes else "")


def validar(passos):
    """Devolve texto do erro (ou "" se a receita está ok)."""
    if not passos:
        return "A receita não tem nenhum passo."
    for i, p in enumerate(passos):
        if p["tipo"] not in TIPOS:
            return f"Passo {i + 1}: tipo desconhecido “{p['tipo']}”."
        if p["tipo"] == "dividir" and i != len(passos) - 1:
            return "“Dividir em partes” precisa ser o ÚLTIMO passo."
    return ""


# ── seleção de páginas ────────────────────────────────────────────────────────────────────────────
def _pagina_em_branco(pg):
    return len(re.sub(r"\W+", "", pg.get_text() or "")) <= 3 and not pg.get_images()


def selecionar(doc, params, vazio):
    """Índices (0-based) das páginas que o seletor do passo escolhe. `vazio`: o que vale sem critério nenhum."""
    n = len(doc)
    ach, criterios = set(), False
    if str(params.get("paginas", "")).strip():
        criterios = True
        ach |= {i for i in mv.parse_paginas(str(params["paginas"]), n) if 0 <= i < n}
    par = params.get("paridade")
    if par:
        criterios = True
        ach |= {i for i in range(n) if (i % 2 == 0) == (par == "impares")}        # página 1 (índice 0) é ímpar
    textos = [_sem_acento(t) for t in str(params.get("textos", "")).splitlines() if t.strip()]
    if textos:
        criterios = True
        for i in range(n):
            corpo = _sem_acento(doc[i].get_text() or "")
            if any(t in corpo for t in textos):
                ach.add(i)
    if params.get("brancas"):
        criterios = True
        ach |= {i for i in range(n) if _pagina_em_branco(doc[i])}
    if not criterios:
        return set(range(n)) if vazio == "todas" else set()
    return ach


def _xy(a, W, H, posicao, margem=22):
    """Posição normalizada (0..1) para colocar a anotação `a` no canto/borda pedido."""
    x0, y0, x1, y1 = mv.metricas_anot(dict(a, x=0, y=0), W, H)
    w, h = x1 - x0, y1 - y0
    lin, col = (posicao.split("_") + ["dir"])[:2]
    x = {"esq": margem, "centro": (W - w) / 2, "dir": W - w - margem}.get(col, W - w - margem)
    y = {"sup": margem, "inf": H - h - margem}.get(lin, margem)
    return max(0.0, x / W), max(0.0, y / H)


def _escrever(pg, texto, posicao, tamanho, cor, caixa=False):
    W, H = pg.rect.width, pg.rect.height
    a = {"t": "carimbo" if caixa else "texto", "x": 0, "y": 0, "txt": texto, "tam": float(tamanho), "cor": cor}
    a["x"], a["y"] = _xy(a, W, H, posicao)
    mv.desenhar_anotacoes(pg, [a])


# ── aplicar um passo ──────────────────────────────────────────────────────────────────────────────
def aplicar_passo(doc, passo, log=print):
    t, p = passo["tipo"], passo.get("params", {})
    info = TIPOS[t]
    n = len(doc)
    if t in ("remover", "manter"):
        sel = selecionar(doc, p, info["vazio"])
        apagar = sorted(sel if t == "remover" else set(range(n)) - sel)
        if t == "manter" and not sel:
            log("   ⚠ “Manter só” sem nenhuma página escolhida: nada foi mantido, o passo foi ignorado.")
            return
        if len(apagar) >= n:
            log("   ⚠ O passo apagaria TODAS as páginas: ignorado.")
            return
        if apagar:
            doc.delete_pages(apagar)
        log(f"   {'Removidas' if t == 'remover' else 'Fora do que ficou'}: {len(apagar)} página(s) → {len(doc)} restam")
    elif t == "reordenar":
        ordem = mv.parse_paginas(str(p.get("ordem", "")), n)
        if not ordem:
            log("   ⚠ Nova ordem vazia: passo ignorado.")
            return
        if not p.get("descartar"):
            ordem += [i for i in range(n) if i not in set(ordem)]
        doc.select(ordem)
        log(f"   Reordenadas: {len(doc)} página(s)")
    elif t == "inverter":
        doc.select(list(range(n - 1, -1, -1)))
        log("   Ordem invertida")
    elif t == "duplicar":
        sel, vezes = selecionar(doc, p, info["vazio"]), max(1, int(p.get("vezes", 2) or 2))
        ordem = []
        for i in range(n):
            ordem += [i] * (vezes if i in sel else 1)
        doc.select(ordem)
        log(f"   {len(sel)} página(s) repetida(s) {vezes}× → {len(doc)} páginas")
    elif t == "girar":
        sel, graus = selecionar(doc, p, info["vazio"]), int(p.get("graus", 90))
        for i in sel:
            pg = doc[i]
            pg.set_rotation((pg.rotation + graus) % 360)
        log(f"   {len(sel)} página(s) giradas {graus}°")
    elif t == "branca":
        sel, qtd, antes = selecionar(doc, p, info["vazio"]), max(1, int(p.get("qtd", 1) or 1)), p.get("onde") == "antes"
        for i in sorted(sel, reverse=True):
            r = doc[i].rect
            for _ in range(qtd):
                doc.new_page(pno=i if antes else i + 1, width=r.width, height=r.height)
        log(f"   {len(sel) * qtd} página(s) em branco inserida(s) → {len(doc)} páginas")
    elif t == "branca_impar":
        if n % 2:
            r = doc[-1].rect
            doc.new_page(pno=-1, width=r.width, height=r.height)
            log("   Total ímpar: uma página em branco acrescentada no fim")
        else:
            log("   Total já é par: nada a fazer")
    elif t == "numerar":
        sel, inicio = selecionar(doc, p, info["vazio"]), int(p.get("inicio", 1) or 0)
        total = len(doc)
        for i in sorted(sel):
            txt = str(p.get("formato", "fls. {n}")).replace("{n}", str(inicio + i)).replace("{total}", str(inicio + total - 1))
            _escrever(doc[i], txt, p.get("posicao", "sup_dir"), p.get("tamanho", 11), p.get("cor", "#000000"))
        log(f"   {len(sel)} página(s) numerada(s) (de {inicio} a {inicio + total - 1})")
    elif t == "carimbo":
        sel = selecionar(doc, p, info["vazio"])
        txt = str(p.get("texto", "")).replace("{DATA}", datetime.date.today().strftime("%d/%m/%Y")).strip("\n")
        if not txt.strip():
            log("   ⚠ Carimbo sem texto: passo ignorado.")
            return
        for i in sorted(sel):
            _escrever(doc[i], txt, p.get("posicao", "sup_esq"), p.get("tamanho", 14), p.get("cor", "#b91c1c"), bool(p.get("caixa", True)))
        log(f"   Carimbo em {len(sel)} página(s)")
    elif t == "reduzir":
        dpi, q = int(p.get("dpi", 150) or 150), int(p.get("qualidade", 70) or 70)
        if hasattr(doc, "rewrite_images"):
            doc.rewrite_images(dpi_threshold=int(dpi * 1.2), dpi_target=dpi, quality=q)
            log(f"   Imagens recomprimidas ({dpi} dpi, JPEG {q}%)")
        else:
            log("   ⚠ Esta versão do PyMuPDF não reduz imagens: só a limpeza foi aplicada.")
    # "dividir" é tratado em processar_arquivo (gera vários arquivos)


def planejar_partes(doc, params, cancelado=None):
    """Lista de listas de índices (as partes) do passo 'dividir'."""
    n = len(doc)
    modo = params.get("modo", "n")
    if modo == "cortes":
        cortes = sorted({i for i in mv.parse_paginas(str(params.get("cortes", "")), n) if 0 <= i < n - 1})
        grupos, ini = [], 0
        for c in cortes:
            grupos.append(list(range(ini, c + 1)))
            ini = c + 1
        grupos.append(list(range(ini, n)))
        return [g for g in grupos if g], []
    if modo == "mb":
        itens = [{"f": 0, "p": i, "rot": 0, "branca": None} for i in range(n)]
        return mv.partir_por_mb(itens, list(range(n)), int(float(params.get("mb", 5)) * 1048576), {0: doc}, cancelado)
    k = max(1, int(params.get("n", 10) or 10))
    return [list(range(i, min(i + k, n))) for i in range(0, n, k)], []


# ── processar um arquivo ──────────────────────────────────────────────────────────────────────────
def _caminho_livre(caminho):
    base, ext = os.path.splitext(caminho)
    c, k = caminho, 2
    while os.path.exists(c):
        c = f"{base} ({k}){ext}"
        k += 1
    return c


def _salvar(doc, destino):
    os.makedirs(os.path.dirname(os.path.abspath(destino)), exist_ok=True)
    tmp = destino + ".tmp_receita"
    doc.save(tmp, garbage=4, deflate=True)
    os.replace(tmp, destino)


def processar_arquivo(passos, caminho, pasta_saida, sufixo="_editado", sobrescrever=False, simular=False,
                      log=print, cancelado=None):
    """Aplica todos os passos a `caminho`. Devolve a lista de arquivos gerados (ou que seriam gerados, se simular)."""
    with open(caminho, "rb") as f:                         # em memória: não segura o arquivo (dá para sobrescrever)
        doc = fitz.open(stream=f.read(), filetype="pdf")
    try:
        if doc.needs_pass:
            raise ValueError("o PDF tem senha")
        n0 = len(doc)
        log(f"📄 {os.path.basename(caminho)}  ({n0} página(s))")
        for i, passo in enumerate(passos, 1):
            if cancelado and cancelado():
                return []
            if passo["tipo"] == "dividir":
                continue
            log(f"  {i}. {resumo(passo)}")
            aplicar_passo(doc, passo, log)
        stem = os.path.splitext(os.path.basename(caminho))[0]
        gerados = []
        ultimo = passos[-1] if passos else None
        if ultimo and ultimo["tipo"] == "dividir":
            log(f"  {len(passos)}. {resumo(ultimo)}")
            partes, avisos = planejar_partes(doc, ultimo.get("params", {}), cancelado)
            for a in avisos:
                log(f"   ⚠ {a}")
            for k, idxs in enumerate(partes, 1):
                destino = os.path.join(pasta_saida, f"{stem}{sufixo}_{k:02d}.pdf")
                destino = destino if simular else _caminho_livre(destino)
                if not simular:
                    sub = fitz.open()
                    for ix in idxs:
                        sub.insert_pdf(doc, from_page=ix, to_page=ix)
                    try:
                        _salvar(sub, destino)
                    finally:
                        sub.close()
                gerados.append(destino)
                log(f"   {'(simulação) ' if simular else '✓ '}parte {k}: págs. {mv.rotulo_pos(idxs)} → {os.path.basename(destino)}")
        else:
            if sobrescrever:
                destino = caminho
            else:
                destino = os.path.join(pasta_saida, f"{stem}{sufixo}.pdf")
                destino = destino if simular else _caminho_livre(destino)
            if not simular:
                _salvar(doc, destino)
            gerados.append(destino)
            log(f"   {'(simulação) ' if simular else '✓ '}{n0} → {len(doc)} página(s) → {os.path.basename(destino)}"
                + ("  [original substituído]" if sobrescrever and not simular else ""))
        return gerados
    finally:
        doc.close()
