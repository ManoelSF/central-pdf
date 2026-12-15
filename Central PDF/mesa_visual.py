# -*- coding: utf-8 -*-
"""
mesa_visual.py — MESA VISUAL DE PDF

Uma tela só para editar um PDF olhando as páginas (miniaturas):
  • selecionar páginas (clique, Ctrl+clique, Shift+clique, ímpares/pares, intervalo, que contêm texto, em branco);
  • remover, girar, multiplicar, reordenar (arrastando), inserir de outro PDF, substituir, página em branco;
  • cortar o documento em partes (faixa ✂ ao lado de cada página) e/ou limitar cada parte a X MB;
  • lista de partes com nome editável e tamanho de cada uma → "Salvar partes".

O arquivo original nunca é alterado. Não depende de planilha, RE nem OCR: serve ao Central PDF
(sub-aba "Mesa visual" de Editar Páginas) e ao programa avulso "Editor PDF".
"""
import os
import re
import sys
import datetime
import queue
import atexit
import shutil
import tempfile
import threading
import unicodedata
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

import fitz
from PIL import Image, ImageTk

try:                                  # log em arquivo das últimas operações (opcional)
    import cpdf_logs
except Exception:
    cpdf_logs = None
try:                                  # cadastro (planilha de pessoas) no formato escolhido pela pessoa
    import cpdf_caminhos as _cadastro
except Exception:
    _cadastro = None
try:                                  # achar dados a ocultar (CPF, nomes, valores…): módulo ocultar_dados.py
    import ocultar_dados
except Exception:
    ocultar_dados = None

try:                                  # limpeza de metadados/comentários/anexos/JavaScript (higienizar ao salvar)
    from modulos_central import pdf_extras as _extras
except Exception:
    _extras = None

# nome (mostrado em “Desfazer: …”) de cada operação que altera a mesa, pelo nome do método que chama _push()
ROTULOS_ACAO = {
    "_aplicar_multi": "Juntar / inserir PDFs", "remover": "Remover páginas", "girar": "Girar páginas",
    "_aplicar_edicao": "Editar página", "_aplicar_anotacoes": "Anotar página", "multiplicar": "Multiplicar páginas",
    "_oc_fim": "Ocultar dados", "tirar_ocultacoes": "Tirar tarjas", "alternar_corte_sel": "Cortar / não cortar",
    "alternar_corte": "Cortar / não cortar", "cortar_a_cada": "Dividir a cada N páginas", "limpar_cortes": "Limpar cortes",
    "inserir_itens": "Inserir páginas", "substituir_itens": "Substituir páginas", "em_branco": "Página em branco",
    "em_branco_impares": "Páginas em branco", "_mover": "Mover páginas", "mover_partes": "Mover partes",
    "juntar_partes": "Juntar partes", "_cortar_em_partes_iguais": "Dividir em partes iguais",
    "dividir_por_marcadores": "Dividir pelos marcadores", "dividir_por_texto": "Dividir por texto",
    "_definir_nome": "Renomear parte", "_aplicar_nomes": "Nomear partes",
}

OPCOES_HIGIENIZAR_PADRAO = {"metadados": True, "comentarios": True, "anexos": True, "javascript": True,
                            "marcadores": False, "links": False}
ROTULOS_HIGIENIZAR = {"metadados": "Metadados (autor, programa, datas, histórico de edição)",
                      "comentarios": "Comentários e marcações do PDF original",
                      "anexos": "Arquivos anexados dentro do PDF",
                      "javascript": "JavaScript embutido",
                      "marcadores": "Marcadores (sumário lateral)",
                      "links": "Links"}

try:                                  # cores do tema escolhido (Visual) e zoom do Windows; sem o tema_central usa os padrões
    from tema_central import PALETA as _PAL, esc, passos_roda, rolagem_da_roda
except Exception:
    _PAL = {}

    def esc(px):
        return int(px)

    def passos_roda(ev):
        d = getattr(ev, "delta", 0) or 0
        return -1 if d > 0 else (1 if d < 0 else 0)

    def rolagem_da_roda(canvas, quando=None):
        canvas.bind("<MouseWheel>", lambda ev: canvas.yview_scroll(passos_roda(ev), "units"))


def _c(papel, padrao=""):
    return _PAL.get(papel, padrao)


MESA_VERSAO = "2026.10.16.2"            # a MESMA mesa serve ao Central PDF e ao Editor PDF (um só arquivo)
FONTE = "Segoe UI"
TAMANHOS = [80, 110, 150, 200, 260]                   # largura das miniaturas
CORES_PARTE = ["#16a34a", "#d97706", "#9333ea", "#0891b2", "#db2777", "#65a30d"]      # (sem azul: é a cor da seleção)


# ──────────────────────────────────────────────────────────────────────────────
#  apoio
# ──────────────────────────────────────────────────────────────────────────────
def _sem_acento(t):
    return "".join(c for c in unicodedata.normalize("NFD", str(t)) if unicodedata.category(c) != "Mn").lower()


def nome_seguro(nome):
    """Nome válido de arquivo no Windows. MANTÉM os acentos (João, Rescisão): só tira o que o Windows não aceita."""
    nome = unicodedata.normalize("NFC", str(nome))
    return re.sub(r"\s+", " ", re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", nome)).strip().rstrip(". ")


def fmt_bytes(n):
    if n < 1024 * 1024:
        return f"{n / 1024:.0f} KB"
    return f"{n / 1048576:.2f} MB"


# (nome na tela, (dpi alvo, qualidade JPEG) ou None)
NIVEIS_COMPRESSAO = [
    ("Nenhuma", None),
    ("Mínima (qualidade quase igual)", (200, 85, 0)),
    ("Média (recomendado)", (150, 70, 1)),
    ("Extrema (arquivo bem pequeno)", (96, 35, 2)),
]


def aplicar_compressao(doc, dpi, qualidade, extra=0):
    """Reduz o peso do documento: imagens (dpi alvo + qualidade JPEG); nível 1+: fontes só com os caracteres usados;
    nível 2: tira metadados/miniaturas e limpa o conteúdo das páginas."""
    if hasattr(doc, "rewrite_images"):
        doc.rewrite_images(dpi_threshold=int(dpi * 1.2), dpi_target=dpi, quality=qualidade)
    if extra >= 1:
        try:
            doc.subset_fonts()
        except Exception:
            pass
    if extra >= 2:
        try:
            doc.scrub(metadata=True, xml_metadata=True, thumbnails=True, javascript=True, embedded_files=False,
                      attached_files=False, hidden_text=False, redactions=False, redact_images=0, remove_links=False,
                      reset_fields=False, reset_responses=False)
        except Exception:
            pass
        for pg in doc:
            try:
                pg.clean_contents()
            except Exception:
                pass


def comprimir_arquivo(origem, destino, nivel):
    """Grava em `destino` uma cópia de `origem` com as imagens reduzidas (dpi, qualidade). Devolve True se comprimiu."""
    doc = fitz.open(origem)
    try:
        aplicar_compressao(doc, *nivel)
        doc.save(destino, garbage=4, deflate=True, deflate_images=True, deflate_fonts=True)
        return True
    finally:
        doc.close()


def parse_paginas(texto, total):
    """'3-5, 49, 8-, -1, ultima' → [índices 0-based, na ordem digitada]. Vazio = nenhuma."""
    res = []
    for tok in [t for t in re.split(r"[;,\s]+", (texto or "").strip().lower()) if t]:
        if tok in ("ultima", "última", "last", "u"):
            res.append(total - 1)
            continue
        m = re.fullmatch(r"(\d+)-(\d*)", tok)
        if m:
            a = int(m.group(1))
            b = int(m.group(2)) if m.group(2) else total
            if a < 1:
                raise ValueError(f"Intervalo inválido: “{tok}”")
            passo = 1 if b >= a else -1
            for n in range(a, b + passo, passo):
                if n > total:
                    break
                res.append(n - 1)
            continue
        m = re.fullmatch(r"-(\d+)", tok)
        if m:
            n = int(m.group(1))
            if 1 <= n <= total:
                res.append(total - n)
            continue
        if tok.isdigit() and int(tok) >= 1:
            if int(tok) > total:
                raise ValueError(f"A página {tok} não existe (o PDF tem {total}).")
            res.append(int(tok) - 1)
            continue
        raise ValueError(f"Não entendi “{tok}”. Use números, intervalos (3-5), 8- (até o fim), -1 (última) ou ultima.")
    return res


def rotulo_pos(posicoes):
    """[0,1,2] → '1–3' ; [4] → '5' ; [0,2] → '1, 3'  (posições 0-based → 1-based)."""
    if not posicoes:
        return "—"
    if len(posicoes) == 1:
        return str(posicoes[0] + 1)
    if list(posicoes) == list(range(posicoes[0], posicoes[-1] + 1)):
        return f"{posicoes[0] + 1}–{posicoes[-1] + 1}"
    return ", ".join(str(p + 1) for p in posicoes)


def grupos_por_cortes(itens):
    """Reparte as posições 0..n-1 em partes, cortando depois de cada item com corte=True."""
    grupos, atual = [], []
    for i, it in enumerate(itens):
        atual.append(i)
        if it.get("corte") and i < len(itens) - 1:
            grupos.append(atual)
            atual = []
    if atual:
        grupos.append(atual)
    return grupos


def _mistura(base, cor, t):
    """Mistura a cor `cor` em `base` (hex #rrggbb) na proporção t (0..1). Se não der para ler, devolve a base."""
    try:
        b = [int(base.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
        c = [int(cor.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
        return "#%02x%02x%02x" % tuple(int(b[k] * (1 - t) + c[k] * t) for k in range(3))
    except Exception:
        return base


def _hex_rgb(h):
    h = (h or "#000000").lstrip("#")
    try:
        return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    except Exception:
        return (0, 0, 0)


def _latin1(txt):
    """A fonte padrão (Helvetica) cobre o português (Latin-1); o que não couber vira “?”."""
    return str(txt).encode("latin-1", "replace").decode("latin-1")


def metricas_anot(a, W, H):
    """Caixa (x0, y0, x1, y1), em pontos da página COMO É VISTA (já girada), de uma anotação. Serve para desenhar e para clicar."""
    t = a.get("t")
    x, y = a["x"] * W, a["y"] * H
    if t == "imagem":
        w = a.get("w", 0.2) * W
        return (x, y, x + w, y + w * a.get("asp", 0.5))
    tam = float(a.get("tam", 14))
    linhas = _latin1(a.get("txt", "")).split("\n") or [""]
    larg = max(fitz.get_text_length(l, fontname="helv", fontsize=tam) for l in linhas)
    alt = tam * 1.25 * len(linhas)
    if t == "carimbo":
        pad = tam * 0.5
        return (x, y, x + larg + 2 * pad, y + alt + pad)
    return (x, y, x + larg, y + alt)


def desenhar_anotacoes(pg, anot):
    """Desenha texto / carimbo / imagem numa página (posições relativas 0..1 da página como é vista; respeita a rotação)."""
    W, H = pg.rect.width, pg.rect.height
    m = pg.derotation_matrix
    rot = pg.rotation
    for a in anot:
        t = a.get("t")
        x0, y0, x1, y1 = metricas_anot(a, W, H)
        cor = _hex_rgb(a.get("cor"))
        if t == "imagem":
            try:
                pg.insert_image(fitz.Rect(x0, y0, x1, y1) * m, filename=a["arq"], rotate=rot)
            except Exception:
                pass
            continue
        tam = float(a.get("tam", 14))
        px, py = x0, y0
        if t == "carimbo":
            px += tam * 0.5
            py += tam * 0.25
            pg.draw_rect(fitz.Rect(x0, y0, x1, y1) * m, color=cor, width=max(1.5, tam / 8))
        for k, linha in enumerate(_latin1(a.get("txt", "")).split("\n")):
            pg.insert_text(fitz.Point(px, py + tam * (0.95 + 1.25 * k)) * m, linha, fontsize=tam, fontname="helv",
                           color=cor, rotate=rot)


# ──────────────────────────────────────────────────────────────────────────────
#  CAMADAS AUTOMÁTICAS da mesa: numeração (fls.), Bates, carimbo / marca d'água e papel timbrado.
#  A mesa guarda a lista `camadas` (o que a pessoa configurou); `resolver_camadas` transforma isso, para cada página,
#  em `it["auto"]` = [ {t:"texto"|"timbre", ...} ] já com o número/texto certo daquela página. `montar_doc` desenha.
#  Assim a miniatura, o cálculo de MB, o salvar e o "enviar para…" mostram exatamente a mesma coisa.
# ──────────────────────────────────────────────────────────────────────────────
TIPOS_CAMADA = {"numerar": "Numeração de folhas", "bates": "Numeração Bates", "carimbo": "Carimbo / marca d'água",
                "timbre": "Papel timbrado"}
CAMADA_PADRAO = {
    "numerar": {"modelo": "fls. {n}", "inicio": 1, "pos": "Inferior direita", "tam": 10, "cor": "Preto", "fundo": True,
                "paginas": "todas", "por_parte": False},
    "bates": {"prefixo": "", "sufixo": "", "digitos": 6, "inicio": 1, "pos": "Inferior direita", "tam": 10, "cor": "Preto",
              "fundo": True, "paginas": "todas", "por_parte": False},
    "carimbo": {"modelo": "CÓPIA {data}", "pos": "Centro", "tam": 48, "cor": "Vermelho", "opac": 30, "angulo": 0,
                "paginas": "todas"},
    "timbre": {"arq": "", "atras": True, "paginas": "todas"},
}
PAGINAS_CAMADA = {"todas": "Todas as páginas", "primeira": "Só a primeira", "ultima": "Só a última",
                  "impares": "Ímpares (1ª, 3ª, 5ª…)", "pares": "Pares (2ª, 4ª, 6ª…)", "selecionadas": "Só as selecionadas agora"}


def aplicar_auto(pg, auto):
    """Desenha na página as operações já resolvidas por `resolver_camadas`."""
    if _extras is None:
        return
    for op in auto:
        try:
            if op["t"] == "texto":
                _extras.escrever_na_pagina(pg, op["txt"], op["pos"], op["tam"], op["cor"], op["margem"], op["fundo"],
                                           op["opac"], op["angulo"], op.get("fonte", "helv"))
            elif op["t"] == "timbre" and op.get("arq") and os.path.isfile(op["arq"]):
                with fitz.open(op["arq"]) as src:
                    pg.show_pdf_page(pg.rect, src, 0, overlay=not op["atras"])
        except Exception:
            pass


def _alvos_camada(grupo, itens, cam):
    """Posições (em ordem) do `grupo` que recebem a camada, conforme o filtro de páginas."""
    modo = cam.get("paginas", "todas")
    if modo == "primeira":
        return grupo[:1]
    if modo == "ultima":
        return grupo[-1:]
    if modo == "impares":
        return grupo[0::2]
    if modo == "pares":
        return grupo[1::2]
    if modo == "selecionadas":
        ids = set(cam.get("ids") or ())
        return [p for p in grupo if itens[p].get("id") in ids]
    return list(grupo)


def _op_camada(cam, n, ultimo, pos, total, arquivo):
    tipo = cam["tipo"]
    cor = _extras.CORES.get(cam.get("cor", "Preto"), (0, 0, 0))
    if tipo == "timbre":
        return {"t": "timbre", "arq": cam.get("arq", ""), "atras": bool(cam.get("atras", True))}
    if tipo == "numerar":
        txt = str(cam.get("modelo", "")).replace("{n}", str(n)).replace("{total}", str(ultimo))
        return {"t": "texto", "txt": txt, "pos": cam.get("pos", "Inferior direita"), "tam": float(cam.get("tam", 10)),
                "cor": cor, "margem": 8, "fundo": bool(cam.get("fundo", True)), "opac": 1.0, "angulo": 0}
    if tipo == "bates":
        txt = _extras.texto_bates(n, cam.get("prefixo", ""), cam.get("sufixo", ""), cam.get("digitos", 6))
        return {"t": "texto", "txt": txt, "pos": cam.get("pos", "Inferior direita"), "tam": float(cam.get("tam", 10)),
                "cor": cor, "margem": 8, "fundo": bool(cam.get("fundo", True)), "opac": 1.0, "angulo": 0}
    if tipo == "carimbo":
        txt = _extras.expandir_texto(str(cam.get("modelo", "")), arquivo, pos + 1, total)
        return {"t": "texto", "txt": txt, "pos": cam.get("pos", "Centro"), "tam": float(cam.get("tam", 48)), "cor": cor,
                "margem": 10, "fundo": False, "opac": max(0.05, min(1.0, float(cam.get("opac", 30)) / 100)),
                "angulo": int(cam.get("angulo", 0) or 0), "fonte": "hebo"}
    return None


def resolver_camadas(itens, camadas, nomes_fonte=()):
    """Preenche `it["auto"]` em cada item de `itens` (sem mexer no resto). `nomes_fonte`: caminhos dos PDFs de origem."""
    for it in itens:
        it.pop("auto", None)
    if not camadas or _extras is None or not itens:
        return
    total = len(itens)
    por_corte = grupos_por_cortes(itens)
    for cam in camadas:
        if not cam.get("ativa", True):
            continue
        grupos = por_corte if cam.get("por_parte") else [list(range(total))]
        for g in grupos:
            alvos = _alvos_camada(g, itens, cam)
            try:
                inicio = int(cam.get("inicio", 1))
            except (TypeError, ValueError):
                inicio = 1
            ultimo = inicio + len(alvos) - 1
            for k, pos in enumerate(alvos):
                it = itens[pos]
                f = it.get("f")
                arq = os.path.basename(nomes_fonte[f]) if (f is not None and 0 <= f < len(nomes_fonte)) else ""
                try:
                    op = _op_camada(cam, inicio + k, ultimo, pos, total, arq)
                except Exception:
                    op = None
                if op:
                    it.setdefault("auto", []).append(op)


def descrever_camada(cam):
    t = cam.get("tipo")
    onde = PAGINAS_CAMADA.get(cam.get("paginas", "todas"), "")
    if t == "numerar":
        return f"Numeração “{cam.get('modelo', '')}” a partir de {cam.get('inicio', 1)} — {cam.get('pos', '')} — {onde}"
    if t == "bates":
        ex = _extras.texto_bates(int(cam.get("inicio", 1) or 1), cam.get("prefixo", ""), cam.get("sufixo", ""),
                                 cam.get("digitos", 6)) if _extras else ""
        return f"Bates {ex}… — {cam.get('pos', '')} — {onde}"
    if t == "carimbo":
        return f"Carimbo “{cam.get('modelo', '')}” — {cam.get('pos', '')} — {onde}"
    if t == "timbre":
        return f"Papel timbrado: {os.path.basename(cam.get('arq', '')) or '(escolha o PDF)'} — "\
               f"{'por trás' if cam.get('atras', True) else 'por cima'} — {onde}"
    return str(t)


# ──────────────────────────────────────────────────────────────────────────────
#  edição da página (omitir / mover / copiar / trocar texto / recortar) — vale para escaneados e digitais
#  it["edic"]    = [ {t, r:[x0,y0,x1,y1] (0..1 da página como é vista), ...}, ... ]   aplicado na ordem
#  it["recorte"] = [x0,y0,x1,y1] (0..1 da página SEM recorte)                         aplicado depois das edições
# ──────────────────────────────────────────────────────────────────────────────
ZOOM_EDIC = 3.0                      # resolução usada para copiar/mover regiões (3x = ~216 dpi)


def tem_modificacao(it):
    return bool(it.get("anot") or it.get("edic") or it.get("recorte") or it.get("auto"))


def cor_ao_redor(img, box, m=3):
    """Cor de fundo (0..1) em volta de uma caixa (px) numa imagem PIL: mediana por canal da moldura externa."""
    x0, y0, x1, y1 = box
    W, H = img.size
    px = []
    for fx0, fy0, fx1, fy1 in ((x0 - m, y0 - m, x1 + m, y0), (x0 - m, y1, x1 + m, y1 + m),
                               (x0 - m, y0, x0, y1), (x1, y0, x1 + m, y1)):
        fx0, fy0, fx1, fy1 = max(0, int(fx0)), max(0, int(fy0)), min(W, int(fx1)), min(H, int(fy1))
        if fx1 > fx0 and fy1 > fy0:
            px.extend(img.crop((fx0, fy0, fx1, fy1)).getdata())
    if not px:
        return (1.0, 1.0, 1.0)
    return tuple(sorted(p[c] for p in px)[len(px) // 2] / 255 for c in range(3))


def _quebrar_linhas(txt, largura, fs):
    linhas = []
    for par in txt.split("\n"):
        atual = ""
        for palavra in par.split(" "):
            teste = (atual + " " + palavra).strip() if atual else palavra
            if atual and fitz.get_text_length(teste, fontname="helv", fontsize=fs) > largura:
                linhas.append(atual)
                atual = palavra
            else:
                atual = teste
        linhas.append(atual)
    return linhas


def aplicar_edicoes(pg, edic):
    rot = pg.rotation
    for e in edic:
        t = e.get("t")
        W, H = pg.rect.width, pg.rect.height
        m = pg.derotation_matrix
        x0, y0, x1, y1 = e["r"]
        r = fitz.Rect(x0 * W, y0 * H, x1 * W, y1 * H)
        r.normalize()
        if r.width < 1 or r.height < 1:
            continue
        pix = pg.get_pixmap(matrix=fitz.Matrix(ZOOM_EDIC, ZOOM_EDIC), alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        box = (r.x0 * ZOOM_EDIC, r.y0 * ZOOM_EDIC, r.x1 * ZOOM_EDIC, r.y1 * ZOOM_EDIC)
        fundo = e.get("fundo") or "auto"
        cor = cor_ao_redor(img, box) if fundo == "auto" else _hex_rgb(fundo)
        trecho = None
        if t in ("mover", "copiar"):
            sub = img.crop(tuple(int(round(v)) for v in box))
            import io
            buf = io.BytesIO()
            sub.save(buf, "PNG")
            trecho = buf.getvalue()
        if t in ("omitir", "mover", "retexto"):
            pg.add_redact_annot(fitz.Rect(r) * m, fill=cor)
            pg.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)
        if trecho is not None:
            nr = fitz.Rect(r.x0 + e.get("dx", 0) * W, r.y0 + e.get("dy", 0) * H,
                           r.x1 + e.get("dx", 0) * W, r.y1 + e.get("dy", 0) * H)
            pg.insert_image(nr * m, stream=trecho, rotate=rot)
        elif t == "retexto":
            txt = _latin1(e.get("txt", ""))
            fs = float(e.get("tam") or 0) or r.height * 0.8
            while True:
                linhas = _quebrar_linhas(txt, r.width - 2, fs)
                if fs <= 5 or len(linhas) * fs * 1.2 <= r.height + 0.5:
                    break
                fs -= 0.5
            tc = _hex_rgb(e.get("cor", "#000000"))
            for k, linha in enumerate(linhas):
                pg.insert_text(fitz.Point(r.x0 + 1, r.y0 + fs * (0.95 + 1.2 * k)) * m, linha, fontsize=fs,
                               fontname="helv", color=tc, rotate=rot)


def aplicar_recorte(pg, rel):
    W, H = pg.rect.width, pg.rect.height
    r = fitz.Rect(rel[0] * W, rel[1] * H, rel[2] * W, rel[3] * H) * pg.derotation_matrix
    r.normalize()
    r = r & pg.mediabox
    if r.width >= 5 and r.height >= 5:
        pg.set_cropbox(r)


def montar_doc(itens, docs):
    """Cria um PDF novo com os `itens` (dicts f/p/rot/branca), na ordem.
    As páginas de cada PDF de origem entram de uma vez só, para as fontes e imagens compartilhadas não serem
    copiadas de novo a cada página (antes o resultado podia sair várias vezes maior que o original)."""
    out = fitz.open()
    usados = {}
    for it in itens:
        if not it.get("branca"):
            usados.setdefault(it["f"], []).append(it["p"])
    base = {}                                            # f → (primeira página de origem copiada, índice dela em `out`)
    for f in sorted(usados):
        lo, hi = min(usados[f]), max(usados[f])
        base[f] = (lo, len(out))
        out.insert_pdf(docs[f], from_page=lo, to_page=hi)
    ocupadas, ordem = set(), []
    for it in itens:
        if it.get("branca"):
            w, h = it["branca"]
            out.new_page(width=w, height=h)
            ordem.append(len(out) - 1)
            continue
        lo, ini = base[it["f"]]
        idx = ini + (it["p"] - lo)
        if idx in ocupadas:                              # a mesma página de novo (multiplicar): cópia própria
            out.fullcopy_page(idx)
            idx = len(out) - 1
        ocupadas.add(idx)
        ordem.append(idx)
    out.select(ordem)
    for k, it in enumerate(itens):
        pg = out[k]
        if it.get("rot"):
            pg.set_rotation((pg.rotation + it["rot"]) % 360)
        if it.get("edic"):
            aplicar_edicoes(pg, it["edic"])
        if it.get("recorte"):
            aplicar_recorte(pg, it["recorte"])
        if it.get("anot"):
            desenhar_anotacoes(pg, it["anot"])
        if it.get("auto"):
            aplicar_auto(pg, it["auto"])
    return out


def tamanho_doc(itens, docs):
    d = montar_doc(itens, docs)
    try:
        return len(d.tobytes(garbage=4, deflate=True))
    finally:
        d.close()


def _tam_item(it, docs, cache):
    chave = (it.get("f"), it.get("p"), it.get("rot"), it.get("branca"), repr(it.get("anot")),
             repr(it.get("edic")), repr(it.get("recorte")), repr(it.get("auto")))
    if chave not in cache:
        cache[chave] = tamanho_doc([it], docs)
    return cache[chave]


def partir_por_mb(itens, posicoes, max_bytes, docs, cancelado=None, cache=None):
    """Reparte `posicoes` (índices em `itens`) em partes de até `max_bytes` (cada parte leva o MAIOR número de
    páginas que couber). Estima pela soma do tamanho de cada página e confirma montando o PDF de verdade.
    Devolve (partes, avisos)."""
    cache = {} if cache is None else cache
    avisos, partes = [], []
    n = len(posicoes)

    def real(a, b):
        return tamanho_doc([itens[posicoes[k]] for k in range(a, b + 1)], docs)

    ini = 0
    while ini < n:
        if cancelado and cancelado():
            break
        fim, soma = ini, _tam_item(itens[posicoes[ini]], docs, cache)
        while fim + 1 < n and soma + _tam_item(itens[posicoes[fim + 1]], docs, cache) <= max_bytes:
            fim += 1
            soma += _tam_item(itens[posicoes[fim]], docs, cache)
        tam = real(ini, fim)
        while tam > max_bytes and fim > ini:
            fim -= 1
            tam = real(ini, fim)
        if tam > max_bytes:
            avisos.append(f"A página {posicoes[ini] + 1} sozinha passa do limite.")
            partes.append([posicoes[ini]])
            ini += 1
            continue
        extras = 0
        while fim + 1 < n and extras < 60 and not (cancelado and cancelado()):      # a estimativa é conservadora
            r = real(ini, fim + 1)
            if r > max_bytes:
                break
            fim, tam, extras = fim + 1, r, extras + 1
        partes.append([posicoes[k] for k in range(ini, fim + 1)])
        ini = fim + 1
    return partes, avisos

# ──────────────────────────────────────────────────────────────────────────────
#  A MESA
# ──────────────────────────────────────────────────────────────────────────────
EXTS_IMAGEM = (".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp")
TIPOS_ENTRADA = [("PDF e imagens", "*.pdf *.jpg *.jpeg *.png *.bmp *.gif *.tif *.tiff *.webp"), ("PDF", "*.pdf"), ("Todos", "*.*")]


def eh_imagem(caminho):
    return str(caminho).lower().endswith(EXTS_IMAGEM)


def imagem_para_pdf(origem, destino):
    """Imagem (JPG, PNG, TIFF com várias páginas…) → PDF em páginas A4 (retrato/paisagem conforme a foto), já girada pela
    orientação da câmera (EXIF) e com no máximo ~300 dpi para não gerar arquivos enormes."""
    import io
    from PIL import ImageOps
    doc = fitz.open()
    try:
        with Image.open(origem) as im:
            for k in range(getattr(im, "n_frames", 1)):
                im.seek(k)
                fr = ImageOps.exif_transpose(im.copy())
                if fr.mode in ("RGBA", "LA", "P"):
                    fr = fr.convert("RGBA")
                    fundo = Image.new("RGB", fr.size, "white")
                    fundo.paste(fr, mask=fr.split()[3])
                    fr = fundo
                elif fr.mode not in ("RGB", "L"):
                    fr = fr.convert("RGB")
                fr.thumbnail((3508, 3508))
                buf = io.BytesIO()
                fr.save(buf, "JPEG", quality=88)
                w, h = fr.size
                pw, ph = (595, 842) if h >= w else (842, 595)
                esc = min(pw / w, ph / h)
                iw, ih = w * esc, h * esc
                page = doc.new_page(width=pw, height=ph)
                page.insert_image(fitz.Rect((pw - iw) / 2, (ph - ih) / 2, (pw + iw) / 2, (ph + ih) / 2), stream=buf.getvalue())
        doc.save(destino)
    finally:
        doc.close()


PLANILHA_PADRAO = ""      # sem caminho de exemplo: cada pessoa escolhe a sua na «Lista de nomes»


class _Fluxo(ttk.Frame):
    """Quadro que quebra os filhos em mais de uma linha quando falta largura: nenhum botão fica escondido em janela
    estreita ou com o zoom do Windows em 125%/150%.  Crie os filhos com este quadro como pai e registre com
    add(widget, padx=(esq, dir), direita=False); os marcados com direita=True ficam encostados à direita quando cabem."""

    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        self._itens = []                       # (widget, esq, dir, direita)
        self._sig = None
        self._agendado = None
        self.bind("<Configure>", lambda e: self._agendar())

    def add(self, w, padx=(0, 4), direita=False):
        if isinstance(padx, int):
            padx = (padx, padx)
        w.place(x=0, y=0)
        self._itens.append((w, esc(padx[0]), esc(padx[1]), direita))
        w.bind("<Configure>", lambda e: self._agendar(), add="+")
        self._agendar()
        return w

    def _agendar(self):
        if self._agendado is None:
            try:
                self._agendado = self.after_idle(self._refluir)
            except tk.TclError:
                pass

    def _refluir(self):
        self._agendado = None
        try:
            larg = self.winfo_width()
            if larg <= 1 or not self._itens:
                return
            esq = [i for i in self._itens if not i[3]]
            dirs = [i for i in self._itens if i[3]]
            linhas = [[]]
            x = 0
            for it in esq:
                w, pe, pd, _d = it
                rw = w.winfo_reqwidth()
                if linhas[-1] and x + pe + rw > larg:
                    linhas.append([])
                    x = 0
                linhas[-1].append((it, x + pe, rw))
                x += pe + rw + pd
            usado = x if linhas[-1] else 0
            if dirs:
                larg_d = sum(i[1] + i[0].winfo_reqwidth() + i[2] for i in dirs)
                if linhas[-1] and usado + larg_d > larg:
                    linhas.append([])
                x = max(0, larg - larg_d)
                for it in dirs:
                    w, pe, pd, _d = it
                    rw = w.winfo_reqwidth()
                    linhas[-1].append((it, x + pe, rw))
                    x += pe + rw + pd
            pos = []
            y = 0
            for lin in linhas:
                if not lin:
                    continue
                alt = max(it[0].winfo_reqheight() for it, _x, _w in lin)
                for it, px, _rw in lin:
                    pos.append((it[0], px, y + (alt - it[0].winfo_reqheight()) // 2))
                y += alt + esc(2)
            total = max(0, y - esc(2))
            sig = tuple((str(w), px, py) for w, px, py in pos) + (total,)
            if sig == self._sig:
                return
            self._sig = sig
            for w, px, py in pos:
                w.place(x=px, y=py)
            if int(self.cget("height") or 0) != total:
                self.configure(height=total)
        except tk.TclError:
            pass


class MesaVisual(ttk.Frame):
    EXTS_ACEITAS = (".pdf",) + EXTS_IMAGEM          # arrastar imagens (JPG, PNG…) também abre na mesa; elas viram PDF
    MULTI_ARQUIVOS = False

    def __init__(self, parent, config=None, var_planilha=None, **kw):
        super().__init__(parent, **kw)
        config = config or {}
        # planilha (RE → nome) usada só na «Lista de nomes»; na Central é a planilha global, no Editor PDF fica guardada aqui
        if var_planilha is None:
            pl = config.get("planilha_nomes") or PLANILHA_PADRAO
            var_planilha = tk.StringVar(value=pl if (pl and (pl == config.get("planilha_nomes") or os.path.isfile(pl))) else "")
        self.var_planilha = var_planilha
        self._base_re = {}                     # caminho → {re sem zeros: nome}
        self._conv = {}                        # imagem → PDF temporário (a mesa só trabalha com PDF; a saída é sempre PDF)
        self._falhas_conv = []
        self.arquivo = None
        self.fontes = []                       # caminhos dos PDFs usados (0 = o aberto)
        self._docs = {}                        # f → fitz.Document (só no thread da tela)
        self.itens = []
        self.sel = set()
        self._ancora = None
        self._desfazer, self._refazer = [], []
        self._prox_id = 1
        self.modificado = False
        self._recentes = [p for p in (config.get("recentes") or []) if isinstance(p, str)][:15]
        self.idx_tam = int(config.get("tam", 2)) if str(config.get("tam", 2)).isdigit() else 2
        self.idx_tam = max(0, min(len(TAMANHOS) - 1, self.idx_tam))
        self._cache = {}                       # (f,p,rot,larg) → PhotoImage
        self._ids_img = {}                     # posição → item de imagem no canvas
        self._arrasto = None
        self._partes = []                      # [{"nome","pos":[...],"tam":int|None}]
        self._nomes = {}                       # tuple(ids) → nome editado
        self._pills = []                       # etiquetas das partes na grade: (x0, y0, x1, y1, parte)
        self._hover_faixa = None
        self._gen = 0
        self._job_partes = None
        self._job_redesenho = None
        self._fila_res = queue.Queue()
        self._pasta_tmp = tempfile.mkdtemp(prefix="mesa_pdf_")          # cópias comprimidas dos PDFs de origem
        self._comp_cache = {}
        self._comp_lock = threading.Lock()
        atexit.register(shutil.rmtree, self._pasta_tmp, True)
        self._ocupado = False

        self.var_saida = tk.StringVar(value=config.get("saida", ""))
        # “Salvar na mesma pasta do PDF”: ligada por padrão (o resultado fica ao lado do original); a pasta escolhida à mão continua
        # guardada e volta quando a opção é desligada
        _mp = config.get("mesma_pasta")
        self.var_mesma = tk.BooleanVar(value=True if _mp is None else bool(_mp))
        self._saida_propria = config.get("saida", "")          # a pasta escolhida à mão (volta quando a opção é desligada)
        self._ultimo_salvamento = None                                                          # o que o último "Salvar" fez (para desfazer)
        self.var_mb = tk.DoubleVar(value=float(config.get("mb", 0) or 0))
        self.var_calc = tk.BooleanVar(value=bool(config.get("calc", True)))
        nomes_niveis = [n for n, _v in NIVEIS_COMPRESSAO]
        self.var_comp = tk.StringVar(value=config.get("compressao") if config.get("compressao") in nomes_niveis else nomes_niveis[0])
        self.var_base = tk.StringVar(value="")
        self.var_modo_salvar = tk.StringVar(value="copia")          # copia | cima  (sempre começa em "cópia": por cima é escolha de cada vez)
        self.var_backup_orig = tk.BooleanVar(value=True)
        self.var_hig = tk.BooleanVar(value=bool(config.get("hig_ligado", False)))          # higienizar ao salvar / enviar
        _hg = config.get("hig_opcoes") or {}
        self.hig_opcoes = {k: bool(_hg.get(k, padrao)) for k, padrao in OPCOES_HIGIENIZAR_PADRAO.items()}
        self.camadas = []                                           # numeração/Bates/carimbo/timbre automáticos (não ficam gravados)
        self._job_cam = None
        self._sobre = None                                         # preenchido só durante um "salvar por cima"
        # Ocultar dados (painel retrátil)
        _ativos = config.get("oc_campos")
        if _ativos is None:
            _ativos = ["valores", "cpf", "nomes"]
        self.var_oc_campos = {k: tk.BooleanVar(value=(k in _ativos)) for k in (ocultar_dados.CHAVES_CAMPOS if ocultar_dados else [])}
        self.var_oc_alvo = tk.StringVar(value=config.get("oc_alvo", "todas"))            # todas | selecionadas
        self.var_oc_modo = tk.StringVar(value=config.get("oc_modo", "preto"))            # preto | branco
        self.var_oc_ocr = tk.BooleanVar(value=bool(config.get("oc_ocr", True)))
        self.var_oc_extra = tk.StringVar(value=config.get("oc_extra", ""))               # textos literais separados por ;
        self.var_oc_aberto = tk.BooleanVar(value=bool(config.get("oc_aberto", False)))
        self._oc = None
        self._oc_job = None
        self._oc_cancelar = False
        self._tess_cmd = None
        self.var_arquivo = tk.StringVar(value="Nenhum arquivo aberto")

        self._montar()
        self.after(150, self._poll)
        self.var_mb.trace_add("write", lambda *_: self._agendar_partes())
        self.var_calc.trace_add("write", lambda *_: self._agendar_partes())
        self.var_comp.trace_add("write", lambda *_: self._agendar_partes())
        self.var_base.trace_add("write", lambda *_: self._agendar_partes(rapido=True))

    # ── interface ────────────────────────────────────────────────────────────
    def _montar(self):
        # ── barra 1: arquivo · desfazer · ver · buscar ação ──
        topo = _Fluxo(self)
        topo.pack(fill="x", padx=8, pady=(6, 0))
        b_abrir = ttk.Button(topo, style="Barra.TButton", text="📂 Abrir…", command=self.abrir_dialogo)
        topo.add(b_abrir, padx=(0, 2))
        _Dica(b_abrir, "Abre um PDF ou imagem (Ctrl+O). Também dá para arrastar arquivos para a janela.")
        mb_rec = ttk.Menubutton(topo, style="Ferr.TMenubutton", text="🕘 Recentes")
        self.menu_recentes = tk.Menu(mb_rec, tearoff=0, postcommand=self._montar_menu_recentes)
        mb_rec["menu"] = self.menu_recentes
        topo.add(mb_rec, padx=(0, 2))
        b_fechar = ttk.Button(topo, style="Ferr.TButton", text="✖ Fechar PDF", command=self.fechar_arquivo)
        topo.add(b_fechar, padx=(0, 2))
        _Dica(b_fechar, "Fecha o PDF desta mesa SEM fechar o programa — solta o arquivo (dá para mover/renomear/apagar no Windows).")
        topo.add(ttk.Label(topo, textvariable=self.var_arquivo, style="Suave.TLabel"), padx=(10, 10))
        # lado direito (fica encostado à direita quando cabe; senão desce para a linha de baixo)
        self.b_desf = ttk.Button(topo, style="Ferr.TButton", text="↶", width=3, command=self.desfazer)
        topo.add(self.b_desf, padx=(0, 0), direita=True)
        self.dica_desf = _Dica(self.b_desf, "Desfazer (Ctrl+Z)")
        self.mb_hist = ttk.Menubutton(topo, style="Ferr.TMenubutton", text="", width=1)
        self.menu_hist = tk.Menu(self.mb_hist, tearoff=0, postcommand=self._montar_menu_historico)
        self.mb_hist["menu"] = self.menu_hist
        topo.add(self.mb_hist, padx=(0, 0), direita=True)
        _Dica(self.mb_hist, "Histórico: escolha até onde desfazer")
        self.b_ref = ttk.Button(topo, style="Ferr.TButton", text="↷", width=3, command=self.refazer)
        topo.add(self.b_ref, padx=(0, 8), direita=True)
        self.dica_ref = _Dica(self.b_ref, "Refazer (Ctrl+Y)")
        self.b_paleta = ttk.Button(topo, style="Barra.TButton", text="🔍 Buscar ação…   Ctrl+K", command=self.abrir_paleta)
        topo.add(self.b_paleta, padx=(0, 10), direita=True)
        _Dica(self.b_paleta, "Digite o que quer fazer (dividir, girar, numerar, comprimir…) e a ação abre na hora.")

        # ── barra 2: o que fazer com as páginas ──
        barra = _Fluxo(self)
        barra.pack(fill="x", padx=8, pady=(0, 4))

        def sep(onde):
            onde.add(tk.Frame(onde, width=1, height=esc(22), bg=_c("borda", "#cbd5e1")), padx=(6, 6))

        def menu_de(onde, rotulo, itens, dica=None, padx=(0, 0)):
            """Botão com lista: itens = [(rótulo, comando, atalho) | None]. None = linha separadora."""
            mb_ = ttk.Menubutton(onde, style="Ferr.TMenubutton", text=rotulo)
            m_ = tk.Menu(mb_, tearoff=0)
            for it in itens:
                if it is None:
                    m_.add_separator()
                else:
                    m_.add_command(label=it[0], command=it[1], accelerator=(it[2] if len(it) > 2 else ""))
            mb_["menu"] = m_
            onde.add(mb_, padx=padx)
            if dica:
                _Dica(mb_, dica)
            return mb_

        def botao(onde, texto, cmd, dica, padx=(0, 0)):
            b_ = ttk.Button(onde, style="Ferr.TButton", text=texto, command=cmd)
            onde.add(b_, padx=padx)
            _Dica(b_, dica)
            return b_

        menu_de(barra, "☑ Selecionar", [
            ("Todas", self.sel_todas, "Ctrl+A"), ("Nenhuma", self.sel_nenhuma, "Esc"), ("Inverter", self.sel_inverter),
            None, ("Ímpares", lambda: self._sel_paridade(0)), ("Pares", lambda: self._sel_paridade(1)),
            ("Intervalo digitado…", self.sel_intervalo), ("Que contêm o texto…", self.sel_texto),
            ("Em branco (sem texto e sem imagem)", self.sel_brancas)],
            "Escolhe as páginas em que os botões ao lado vão agir (ou clique nas miniaturas; Ctrl/Shift para várias).")
        sep(barra)
        botao(barra, "🗑 Remover", self.remover, "Remove as páginas selecionadas (Delete).")
        menu_de(barra, "⟳ Girar", [
            ("90° para a direita", lambda: self.girar(90), "R"), ("90° para a esquerda", lambda: self.girar(-90), "Shift+R"),
            ("180° (de cabeça para baixo)", lambda: self.girar(180), "Ctrl+R")],
            "Gira as páginas selecionadas.")
        botao(barra, "⧉ Multiplicar…", self.multiplicar, "Repete as páginas selecionadas N vezes (Ctrl+D).")
        sep(barra)
        menu_de(barra, "✂ Dividir", [
            ("Cortar depois da página selecionada", self.alternar_corte_sel, "C"),
            ("Dividir ao meio", self.dividir_ao_meio),
            ("Dividir em N partes iguais…", self.dividir_em_n_partes),
            ("Dividir a cada N páginas…", self.cortar_a_cada),
            ("Dividir pelos marcadores do PDF", self.dividir_por_marcadores),
            ("Dividir antes das páginas que contêm um texto…", self.dividir_por_texto),
            ("Dividir por tamanho (limite de MB)…", self._focar_mb),
            ("Limpar todos os cortes", self.limpar_cortes),
            None, ("Nomear as partes…", self.nomear_partes, "F3"),
            ("Dar nome às partes por uma lista (códigos e cadastro)…", self.nomear_por_lista)],
            "Divide o documento em partes (ao meio, em N partes, pelos marcadores, por texto, onde você cortar ou por limite de MB) "
            "e dá nome a cada uma. Também dá para clicar na faixa entre as miniaturas.")
        menu_de(barra, "➕ Inserir", [
            ("Páginas de outro PDF depois da seleção…", self.inserir_de_outro, "I"),
            ("Substituir a seleção por páginas de outro PDF…", self.substituir),
            None, ("Página em branco depois da seleção", self.em_branco, "B"),
            ("Página em branco depois de cada ímpar (frente e verso)", self.em_branco_impares)],
            "Traz páginas de outro PDF ou acrescenta páginas em branco.")
        sep(barra)
        botao(barra, "✎ Editar página", self.editar_pagina,
              "Abre a página em tela cheia: omitir, mover, copiar, trocar texto e recortar áreas (serve para escaneados). (E)")
        botao(barra, "✍ Anotar", self.anotar, "Escreve texto, carimbo (APROVADO, data…) ou uma assinatura em imagem na página. (N)")
        self.btn_camadas = botao(barra, "🏷 Numerar / carimbar", self.abrir_camadas,
                                 "Numeração de folhas, Bates, carimbo / marca d'água e papel timbrado nas páginas, com prévia nas "
                                 "miniaturas. Só vale ao salvar ou enviar; o original não muda. (M)")
        if ocultar_dados is not None:
            self.btn_oc = ttk.Button(barra, style="Ferr.TButton", text="", command=self._alternar_oc)
            barra.add(self.btn_oc, padx=(0, 0))
            _Dica(self.btn_oc, "Abre/fecha o painel para ocultar dados sensíveis (valores, CPF, nomes, RG, telefone, e-mail…) com tarja preta.")
            self._montar_painel_oc()
        self.btn_enviar = ttk.Button(topo, style="Barra.TButton", text="↗ Enviar para…", command=self.enviar_para_ferramenta)
        topo.add(self.btn_enviar, padx=(0, 0), direita=True)
        _Dica(self.btn_enviar, "Manda o que está na mesa (já com as suas edições, sem precisar salvar) para outra ferramenta: converter para JPG/Word/Excel, "
                               "numerar, carimbar, higienizar, reduzir, OCR, renomear, enviar para as pastas… (Ctrl+E)\n"
                               "Atalho: segure SHIFT e clique direto na ferramenta da barra lateral.")

        # a linha de status reserva o lugar dela ANTES do corpo: em janela baixa quem encolhe é o corpo, nunca a status
        self.lbl_status = ttk.Label(self, text="", style="Suave.TLabel")
        self.lbl_status.pack(side="bottom", fill="x", padx=10, pady=(0, 4))
        corpo = ttk.Frame(self)
        corpo.pack(fill="both", expand=True, padx=8, pady=4)

        self._corpo = corpo
        if ocultar_dados is not None and self.var_oc_aberto.get():
            self._pn_oc.pack(fill="x", padx=8, pady=(2, 2), before=corpo)
        self._rotular_btn_oc()

        # ── lado direito: partes e salvar ──
        # A coluna da direita rola sozinha quando a janela é baixa (tela pequena ou zoom alto): nada fica cortado.
        dir_ext = ttk.Frame(corpo, width=esc(450))
        dir_ext.pack(side="right", fill="y", padx=(8, 0))
        dir_ext.pack_propagate(False)
        self._cv_dir = tk.Canvas(dir_ext, highlightthickness=0, bd=0, bg=_c("fundo", "#f3f4f6"))
        self._sb_dir = ttk.Scrollbar(dir_ext, orient="vertical", command=self._cv_dir.yview)
        self._cv_dir.configure(yscrollcommand=self._sb_dir.set)
        self._cv_dir.pack(side="left", fill="both", expand=True)
        dir_ = ttk.Frame(self._cv_dir)
        self._win_dir = self._cv_dir.create_window((0, 0), window=dir_, anchor="nw")
        self._ajustando_dir = False

        def ajustar_dir(_e=None):
            if self._ajustando_dir:
                return
            self._ajustando_dir = True
            try:
                alt_v = self._cv_dir.winfo_height()
                if alt_v <= 1:
                    return
                precisa = dir_.winfo_reqheight() > alt_v + 1
                if precisa and not self._sb_dir.winfo_ismapped():
                    self._sb_dir.pack(side="right", fill="y", before=self._cv_dir)
                elif not precisa and self._sb_dir.winfo_ismapped():
                    self._sb_dir.pack_forget()
                self._cv_dir.update_idletasks()
                larg = self._cv_dir.winfo_width()
                alt = max(alt_v, dir_.winfo_reqheight())
                self._cv_dir.itemconfigure(self._win_dir, width=larg, height=alt)
                self._cv_dir.configure(scrollregion=(0, 0, larg, alt))
                if not precisa:
                    self._cv_dir.yview_moveto(0)
            finally:
                self._ajustando_dir = False
        self._cv_dir.bind("<Configure>", ajustar_dir)
        dir_.bind("<Configure>", ajustar_dir)

        rolagem_da_roda(self._cv_dir, quando=self._sb_dir.winfo_ismapped)       # roda/touchpad também sobre os itens da coluna
        # o quadro Salvar fica fixo embaixo (fora da rolagem): o botão principal está sempre à vista
        sai = ttk.LabelFrame(dir_ext, text=" Salvar ")
        sai.pack(side="bottom", fill="x", pady=(6, 0), before=self._cv_dir)
        ttk.Label(sai, text="Pasta de saída:").grid(row=0, column=0, sticky="w", padx=8, pady=(6, 2))
        self.ent_saida = ttk.Entry(sai, textvariable=self.var_saida)
        self.ent_saida.grid(row=0, column=1, sticky="ew", pady=(6, 2))
        self.btn_saida = ttk.Button(sai, text="…", width=3, command=self._escolher_saida)
        self.btn_saida.grid(row=0, column=2, padx=6, pady=(6, 2))
        chk_mesma = ttk.Checkbutton(sai, text="Salvar na mesma pasta do PDF", variable=self.var_mesma, command=self._atualizar_mesma_pasta)
        chk_mesma.grid(row=1, column=0, columnspan=3, sticky="w", padx=8, pady=(0, 2))
        _Dica(chk_mesma, "Ligado: o resultado é gravado ao lado do PDF que você abriu (a pasta de saída acima só é usada quando desligado).\n"
                         "O original nunca é alterado e nada é sobrescrito: nome repetido ganha “ (2)”.")
        ttk.Label(sai, text="Nome base:").grid(row=2, column=0, sticky="w", padx=8, pady=2)
        ttk.Entry(sai, textvariable=self.var_base).grid(row=2, column=1, columnspan=2, sticky="ew", padx=(0, 6), pady=2)
        fr_bt = ttk.Frame(sai)
        fr_bt.grid(row=3, column=0, columnspan=3, sticky="ew", padx=8, pady=(6, 2))
        fr_bt.columnconfigure(0, weight=1)
        self.btn_salvar = ttk.Button(fr_bt, text="💾 Salvar partes", command=self.salvar)
        try:
            self.btn_salvar.configure(style="Accent.TButton")
        except Exception:
            pass
        self.btn_salvar.grid(row=0, column=0, sticky="ew")
        b_sel = ttk.Button(fr_bt, text="📤 Só a seleção…", command=self.salvar_selecao)
        b_sel.grid(row=0, column=1, padx=(6, 0))
        _Dica(b_sel, "Salva só as páginas selecionadas: juntas num PDF (na ordem), em blocos ou uma por arquivo (sempre como cópia). (Ctrl+Shift+S)")
        _Dica(self.btn_salvar, "Grava o resultado da mesa em arquivo(s) novo(s). (Ctrl+S)")
        self.btn_mais = ttk.Button(sai, style="Ferr.TButton", text="▸ Mais opções", command=lambda: self._mostrar_mais(None))
        self.btn_mais.grid(row=4, column=0, columnspan=3, sticky="w", padx=4, pady=(0, 2))
        self.f_mais = ttk.Frame(sai)                       # modo (cópia / por cima), backup e higienizar: escondidos até pedir
        self.f_mais.grid(row=5, column=0, columnspan=3, sticky="w", padx=8)
        f_modo = ttk.Frame(self.f_mais)
        f_modo.pack(anchor="w")
        r1 = ttk.Radiobutton(f_modo, text="Como cópia (novo arquivo)", value="copia", variable=self.var_modo_salvar,
                             command=self._atualizar_modo_salvar)
        r1.pack(side="left")
        r2 = ttk.Radiobutton(f_modo, text="Por cima do original", value="cima", variable=self.var_modo_salvar,
                             command=self._atualizar_modo_salvar)
        r2.pack(side="left", padx=(12, 0))
        _Dica(r1, "Saída vazia = pasta do original. O original NÃO é alterado e nada é sobrescrito.")
        _Dica(r2, "Troca o PDF original pelo resultado da mesa (precisa ser 1 arquivo só: sem cortes). Pede confirmação.")
        self.chk_backup = ttk.Checkbutton(self.f_mais, text="Guardar o original como backup (nome_ORIGINAL.pdf)", variable=self.var_backup_orig)
        self.chk_backup.pack(anchor="w", padx=18)
        f_hig = ttk.Frame(self.f_mais)
        f_hig.pack(anchor="w", pady=(2, 4))
        c_hig = ttk.Checkbutton(f_hig, text="🧹 Higienizar ao salvar", variable=self.var_hig)
        c_hig.pack(side="left")
        b_hig = ttk.Button(f_hig, text="Opções…", command=self._opcoes_higienizar)
        b_hig.pack(side="left", padx=(8, 0))
        _Dica(c_hig, "Ao salvar (ou enviar para outra ferramenta), remove do PDF o que ele carrega além do conteúdo visível: "
                     "metadados, comentários, anexos e JavaScript (escolha em Opções…). O texto das páginas não é alterado.")
        self.f_mais.grid_remove()
        self.lbl_aviso_salvar = ttk.Label(sai, text="", style="Suave.TLabel", wraplength=esc(420), justify="left")
        # (o aviso fica só como dica nos botões de opção: em janela baixa ele empurrava o Salvar para fora)
        self.btn_desf_salvar = ttk.Button(sai, text="↩ Desfazer o último salvamento", command=self.desfazer_salvamento, state="disabled")
        self.btn_desf_salvar.grid(row=6, column=0, columnspan=3, sticky="ew", padx=8, pady=(0, 2))
        _Dica(self.btn_desf_salvar, "Desfaz o último “Salvar”: apaga os arquivos que ele criou ou, se foi “por cima do original”, devolve o original (precisa do backup).")
        self._atualizar_modo_salvar()
        if self.var_modo_salvar.get() != "cima":
            self._mostrar_mais(False)
        self.var_hig.trace_add("write", lambda *_: self._mostrar_mais(self.f_mais.winfo_manager() != ""))
        sai.columnconfigure(1, weight=1)
        self._atualizar_mesma_pasta()

        quad = ttk.LabelFrame(dir_, text=" Partes (como vai salvar) ")
        quad.pack(fill="both", expand=True)
        self.lbl_partes = ttk.Label(quad, text="", style="Suave.TLabel", wraplength=esc(420), justify="left")
        self.lbl_partes.pack(anchor="w", padx=8, pady=(6, 2))
        ctrl = ttk.Frame(quad)                    # controles ficam ancorados embaixo: em janela baixa quem encolhe é a lista
        ctrl.pack(side="bottom", fill="x")
        tv_f = ttk.Frame(quad)
        tv_f.pack(fill="both", expand=True, padx=8)
        self.tv = ttk.Treeview(tv_f, columns=("n", "pags", "qtd", "nome", "tam"), show="headings", height=3)
        for c, t, w, a in (("n", "#", 28, "center"), ("pags", "Páginas", 70, "w"), ("qtd", "Qtd", 36, "center"),
                           ("nome", "Nome (2 cliques edita)", 150, "w"), ("tam", "Tamanho", 76, "e")):
            self.tv.heading(c, text=t)
            self.tv.column(c, width=w, anchor=a, stretch=(c == "nome"))
        sb = ttk.Scrollbar(tv_f, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tv.pack(side="left", fill="both", expand=True)
        self.tv.bind("<<TreeviewSelect>>", self._linha_escolhida)
        self.tv.bind("<Double-1>", self._editar_nome)
        self.tv.bind("<ButtonPress-1>", self._tv_apertou)
        self.tv.bind("<B1-Motion>", self._tv_moveu)
        self.tv.bind("<ButtonRelease-1>", self._tv_soltou)
        self.tv.tag_configure("alvo", background=_c("perigo_hover", "#fecaca"))
        self._tv_arr = None
        f_mv = _Fluxo(ctrl)
        f_mv.pack(fill="x", padx=8, pady=(4, 0))
        for texto, cmd, dica in (
                ("▲", lambda: self.subir_partes(), "Sobe a(s) parte(s) selecionada(s) na ordem (ou arraste as linhas)."),
                ("▼", lambda: self.descer_partes(), "Desce a(s) parte(s) selecionada(s) na ordem (ou arraste as linhas)."),
                ("🔗 Juntar", lambda: self.juntar_partes(), "Junta as partes selecionadas numa só, na ordem em que aparecem na lista.")):
            b = ttk.Button(f_mv, style="Barra.TButton", text=texto, command=cmd, width=3 if len(texto) == 1 else None)
            f_mv.add(b, padx=(0, 4))
            _Dica(b, dica)
        _Dica(self.tv, "Ctrl/Shift = várias partes · arraste as linhas para mover · 2 cliques no nome para editar.")

        f_mb = ttk.Frame(ctrl)
        f_mb.pack(fill="x", padx=8, pady=(6, 0))
        ttk.Label(f_mb, text="Limite por parte:").pack(side="left")
        sp = ttk.Spinbox(f_mb, from_=0, to=500, increment=0.5, textvariable=self.var_mb, width=6)
        sp.pack(side="left", padx=4)
        self.sp_mb = sp
        ttk.Label(f_mb, text="MB (0 = sem)").pack(side="left")
        _Dica(sp, "Cada parte leva o maior número de páginas que couber no limite\n(limite comum de tribunais: 5 a 10 MB).")
        b_ln = ttk.Button(f_mv, style="Barra.TButton", text="✎ Nomear partes…", command=self.nomear_partes)
        f_mv.add(b_ln, padx=(4, 4))                 # (dividir a cada N páginas / limpar cortes: menu “✂ Dividir” e Ctrl+K)
        f_cp = ttk.Frame(ctrl)
        f_cp.pack(fill="x", padx=8, pady=(6, 0))
        ttk.Label(f_cp, text="Compressão:").pack(side="left")
        cb = ttk.Combobox(f_cp, textvariable=self.var_comp, state="readonly", width=18,
                          values=[n for n, _v in NIVEIS_COMPRESSAO])
        cb.pack(side="left", padx=6)
        self.cb_comp = cb
        _Dica(b_ln, "Dá nome a todas as partes de uma vez: padrão (“Contrato - Parte 1”), 1ª linha de texto de cada parte, "
                    "título do marcador ou lista colada. (F3)\nTambém dá para dar 2 cliques na etiqueta colorida da parte, nas miniaturas.")
        _Dica(cb, "Reduz o peso das imagens ao salvar (os tamanhos da lista e o limite de MB já contam com isso).\n"
                  "Mínima: quase sem perda · Média: bom para protocolo · Extrema: arquivo bem pequeno (imagens com menos qualidade).\n"
                  "Não mexe no texto das páginas.")
        ttk.Checkbutton(f_cp, text="Mostrar tamanhos", variable=self.var_calc).pack(side="left", padx=(8, 0))
        ttk.Frame(ctrl, height=6).pack()

        # ── lado esquerdo: as páginas ──
        esq = ttk.Frame(corpo)
        esq.pack(side="left", fill="both", expand=True)
        self.cv = tk.Canvas(esq, bg=_c("canvas", "#e9edf5"), highlightthickness=0)
        vsb = ttk.Scrollbar(esq, orient="vertical", command=self.cv.yview)
        self.cv.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.cv.pack(side="left", fill="both", expand=True)
        self.cv.bind("<Configure>", lambda e: self._redesenho_agendado())
        self.cv.bind("<ButtonPress-1>", self._apertou)
        self.cv.bind("<B1-Motion>", self._moveu)
        self.cv.bind("<ButtonRelease-1>", self._soltou)
        self.cv.bind("<Double-Button-1>", self._duplo)
        self.cv.bind("<Button-3>", self._menu_contexto)
        self.cv.bind("<Motion>", self._mouse_mexeu)
        self.cv.bind("<Leave>", lambda e: (self.cv.delete("hover_corte"), setattr(self, "_hover_faixa", None)))
        self.cv.bind("<MouseWheel>", self._roda)
        self.cv.bind("<Delete>", lambda e: self.remover())
        self.cv.bind("<Control-a>", lambda e: self.sel_todas())
        self.cv.bind("<Control-z>", lambda e: self.desfazer())
        self.cv.bind("<Control-y>", lambda e: self.refazer())
        self.cv.bind("<Enter>", lambda e: self.cv.focus_set())
        self._ligar_atalhos()

        self._desenhar_vazio()

    # ── arquivos ─────────────────────────────────────────────────────────────
    def aceita_arquivos(self):
        return True

    def _para_pdf(self, caminho):
        """Imagem → PDF temporário (com o mesmo nome, .pdf); PDF fica como está."""
        if not eh_imagem(caminho):
            return caminho
        k = os.path.normcase(os.path.abspath(caminho))
        if k in self._conv and os.path.isfile(self._conv[k]):
            return self._conv[k]
        pasta = tempfile.mkdtemp(prefix="img", dir=self._pasta_tmp)
        destino = os.path.join(pasta, (nome_seguro(os.path.splitext(os.path.basename(caminho))[0]) or "imagem") + ".pdf")
        imagem_para_pdf(caminho, destino)
        self._conv[k] = destino
        return destino

    def _original_de(self, caminho_pdf):
        """Caminho original (imagem) de um PDF temporário convertido; senão, o próprio caminho."""
        for orig, tmp in self._conv.items():
            if tmp == caminho_pdf:
                return orig
        return caminho_pdf

    def receber_arquivos(self, caminhos):
        self._falhas_conv = []
        pdfs = self._expandir_pdfs(caminhos)
        if not pdfs:
            raise ValueError("Arraste um ou mais arquivos PDF ou imagens (JPG, PNG, TIFF…)."
                             + ("\n" + "\n".join(self._falhas_conv) if self._falhas_conv else ""))
        if len(pdfs) == 1 and not self.itens:
            self.abrir(pdfs[0])
            return f"“{os.path.basename(pdfs[0])}” aberto na Mesa visual."
        r = self._dialogo_multi(pdfs)                    # ordem, juntar, inserir…
        if not r:
            return "Nada foi alterado."
        return self._aplicar_multi(r["acao"], r["entradas"])

    # ── vários PDFs de uma vez (arrastar 2 ou mais, ou escolher vários em “Abrir PDF…”) ──────────────────
    @staticmethod
    def _chave_natural(nome):
        nome = os.path.basename(str(nome)).lower()
        return [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", nome)]

    def _expandir_pdfs(self, caminhos):
        """Os PDFs da lista (pastas entram com os PDFs de dentro, em ordem natural), sem repetir."""
        vistos, pdfs = set(), []
        ok = lambda f: f.lower().endswith(".pdf") or eh_imagem(f)                  # PDF ou imagem (vira PDF)
        for p in caminhos:
            if os.path.isdir(p):
                lista = [os.path.join(p, f) for f in sorted(os.listdir(p), key=self._chave_natural) if ok(f)]
            elif os.path.isfile(p) and ok(p):
                lista = [p]
            else:
                lista = []
            for q in lista:
                k = os.path.normcase(os.path.abspath(q))
                if k not in vistos:
                    vistos.add(k)
                    try:
                        pdfs.append(self._para_pdf(q))
                    except Exception as e:
                        self._falhas_conv.append(f"{os.path.basename(q)}: não consegui converter a imagem ({e})")
        if self._falhas_conv and pdfs:
            self.after(100, lambda: self._avisar_falhas(list(self._falhas_conv)))
        return pdfs

    def _itens_do_arquivo(self, caminho):
        """(itens, erro): uma página da mesa por página do PDF."""
        try:
            with fitz.open(caminho) as d:
                if d.needs_pass:
                    raise ValueError("o PDF tem senha")
                n = len(d)
        except Exception as e:
            return None, str(e)
        f = self._indice_fonte(caminho)
        return [self._novo_item(f, i) for i in range(n)], ""

    def _novos_itens(self, caminhos):
        itens, falhas = [], []
        for c in caminhos:
            novos, erro = self._itens_do_arquivo(c)
            if novos is None:
                falhas.append(f"{os.path.basename(c)}: {erro}")
            else:
                itens.extend(novos)
        return itens, falhas

    def _rotulo_arquivo(self, caminho):
        try:
            with fitz.open(caminho) as d:
                return f"{os.path.basename(caminho)}   ({len(d)} pág.)"
        except Exception:
            return f"{os.path.basename(caminho)}   (não consegui abrir)"

    def _dialogo_multi(self, pdfs):
        """Janela: lista dos arquivos (arrastados + o já aberto) para ORDENAR (setas, A→Z…) e escolher o que fazer.
        Devolve {"acao","entradas"} ou None."""
        topo = self.winfo_toplevel()
        win = tk.Toplevel(topo)
        win.title("Vários PDFs — juntar / inserir")
        win.transient(topo)
        win.resizable(False, False)
        tem_aberto = bool(self.itens)
        entradas = []
        if tem_aberto:
            entradas.append({"tipo": "aberto", "caminho": self.arquivo or "",
                             "rotulo": f"📄 {os.path.basename(self.arquivo or 'PDF aberto')}   ({len(self.itens)} pág.)  ← o que já está aberto"})
        entradas += [{"tipo": "arq", "caminho": p, "rotulo": self._rotulo_arquivo(p), "ordem0": k} for k, p in enumerate(pdfs)]
        ttk.Label(win, text=("Escolha a ORDEM e o que fazer com os PDFs." if len(pdfs) > 1 else "O que fazer com o PDF arrastado?"),
                  font=(FONTE, 11, "bold")).pack(anchor="w", padx=14, pady=(12, 2))
        ttk.Label(win, text="Selecione um item e use ▲ ▼, ou ordene por nome. O resultado segue a ordem desta lista.",
                  style="Suave.TLabel").pack(anchor="w", padx=14)
        corpo = ttk.Frame(win)
        corpo.pack(fill="x", padx=14, pady=8)
        lb = tk.Listbox(corpo, height=min(12, max(5, len(entradas))), width=78, activestyle="dotbox", exportselection=False, font=(FONTE, 10))
        lb.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(corpo, orient="vertical", command=lb.yview)
        sb.pack(side="left", fill="y")
        lb.configure(yscrollcommand=sb.set)
        lat = ttk.Frame(corpo)
        lat.pack(side="left", padx=(8, 0), fill="y")

        def redesenha(sel=None):
            lb.delete(0, "end")
            for i, e in enumerate(entradas, 1):
                lb.insert("end", f"{i:>2}.  {e['rotulo']}")
            if sel is not None and 0 <= sel < len(entradas):
                lb.selection_set(sel)
                lb.see(sel)

        def mover(d):
            s = lb.curselection()
            if not s:
                return
            i, j = s[0], s[0] + d
            if 0 <= j < len(entradas):
                entradas[i], entradas[j] = entradas[j], entradas[i]
                redesenha(j)

        def ordenar(chave, reverso=False):
            entradas.sort(key=chave, reverse=reverso)
            redesenha(0)
        nome_de = lambda e: self._chave_natural(e["caminho"])
        data_de = lambda e: os.path.getmtime(e["caminho"]) if e["caminho"] and os.path.exists(e["caminho"]) else 0

        def tirar():
            s = lb.curselection()
            if s and entradas[s[0]]["tipo"] == "arq":
                del entradas[s[0]]
                redesenha(min(s[0], len(entradas) - 1))
        for txt, cmd in (("▲ Subir", lambda: mover(-1)), ("▼ Descer", lambda: mover(+1)),
                         ("A → Z", lambda: ordenar(nome_de)), ("Z → A", lambda: ordenar(nome_de, True)),
                         ("Mais antigo 1º", lambda: ordenar(data_de)), ("Como arrastei", lambda: ordenar(lambda e: (e["tipo"] != "aberto", e.get("ordem0", 0)))),
                         ("✖ Tirar da lista", tirar)):
            ttk.Button(lat, text=txt, width=15, command=cmd).pack(pady=2)
        redesenha(0)

        acao = tk.StringVar(value="juntar" if tem_aberto else "juntar_novo")
        fa = ttk.LabelFrame(win, text=" O que fazer ")
        fa.pack(fill="x", padx=14, pady=(0, 8))
        opcoes = []
        if tem_aberto:
            opcoes += [("juntar", "🔗 Juntar tudo nesta mesa, na ordem da lista (o PDF aberto entra onde está na lista)"),
                       ("fim", "⤓ Colocar os arquivos no FIM do PDF aberto"),
                       ("inicio", "⤒ Colocar os arquivos no INÍCIO do PDF aberto")]
            if self.sel:
                opcoes.append(("depois_sel", "➕ Inserir os arquivos depois da(s) página(s) selecionada(s) na mesa"))
            opcoes.append(("substituir", "🔁 Abrir só estes, juntos (descarta o PDF aberto)"))
            if len(pdfs) == 1:
                opcoes.append(("doador", "🪟 Abrir como PDF doador (janela ao lado: escolho as páginas e arrasto)"))
        else:
            opcoes += [("juntar_novo", "🔗 Abrir todos juntos na mesa, na ordem da lista"), ("primeiro", "📄 Abrir só o primeiro da lista")]
        for v, txt in opcoes:
            ttk.Radiobutton(fa, text=txt, value=v, variable=acao).pack(anchor="w", padx=10, pady=2)
        r = {"v": None}

        def ok():
            arqs = [e for e in entradas if e["tipo"] == "arq"]
            if not arqs and acao.get() != "juntar":
                return
            r["v"] = {"acao": acao.get(), "entradas": list(entradas)}
            win.destroy()
        bt = ttk.Frame(win)
        bt.pack(fill="x", padx=14, pady=(0, 14))
        b = ttk.Button(bt, text="✔ OK", command=ok)
        try:
            b.configure(style="Accent.TButton")
        except Exception:
            pass
        b.pack(side="right")
        ttk.Button(bt, text="Cancelar", command=win.destroy).pack(side="right", padx=8)
        win.bind("<Escape>", lambda e: win.destroy())
        win.update_idletasks()
        x = topo.winfo_rootx() + (topo.winfo_width() - win.winfo_reqwidth()) // 2
        y = topo.winfo_rooty() + (topo.winfo_height() - win.winfo_reqheight()) // 4
        win.geometry(f"+{max(0, x)}+{max(0, y)}")
        win.grab_set()
        win.wait_window()
        return r["v"]

    def _aplicar_multi(self, acao, entradas):
        arquivos = [e["caminho"] for e in entradas if e["tipo"] == "arq"]
        nomes = f"{len(arquivos)} arquivo(s)"
        if acao == "doador":
            self.abrir_origem("inserir", arquivos[0])
            return f"“{os.path.basename(arquivos[0])}” aberto como PDF doador."
        if acao in ("juntar_novo", "primeiro", "substituir"):
            if self.itens and not self._confirmar_descartar():
                return "Mantive o PDF que já estava aberto."
            if acao == "primeiro":
                self.abrir(arquivos[0])
                return f"“{os.path.basename(arquivos[0])}” aberto na Mesa visual."
            self.abrir(arquivos[0])
            novos, falhas = self._novos_itens(arquivos[1:])
            if novos:
                self._push()
                self.itens.extend(novos)
                self._depois_de_mudar()
            if len(arquivos) > 1:
                self.var_base.set(self.var_base.get() + "_juntado")
            self.var_arquivo.set(f"{os.path.basename(arquivos[0])}  + {len(arquivos) - 1} arquivo(s)  ·  {len(self.itens)} página(s)")
            self._avisar_falhas(falhas)
            return f"{nomes} juntados na mesa ({len(self.itens)} páginas)."
        if acao == "juntar":
            blocos, falhas = [], []
            for e in entradas:
                if e["tipo"] == "aberto":
                    blocos.append(list(self.itens))
                else:
                    novos, f = self._novos_itens([e["caminho"]])
                    blocos.append(novos)
                    falhas += f
            self._push()
            self.itens = [it for b in blocos for it in b]
            self.sel = set()
            self._depois_de_mudar()
            msg = f"{nomes} juntados com o PDF aberto ({len(self.itens)} páginas)."
        else:                                            # fim · início · depois da seleção
            novos, falhas = self._novos_itens(arquivos)
            if acao == "inicio":
                pos = 0
            elif acao == "depois_sel" and self.sel:
                pos = max(self.sel) + 1
            else:
                pos = len(self.itens)
            self.inserir_itens(novos, pos)
            msg = f"{nomes} inseridos ({len(novos)} páginas, a partir da posição {pos + 1})."
        self.var_arquivo.set(f"{os.path.basename(self.arquivo or '')}  + {len(arquivos)} arquivo(s)  ·  {len(self.itens)} página(s)")
        self._avisar_falhas(falhas)
        return msg

    def _avisar_falhas(self, falhas):
        if falhas:
            messagebox.showwarning("Alguns PDFs não entraram", "\n".join(falhas[:8]), parent=self.winfo_toplevel())

    def _perguntar_substituir_inserir(self, pdfs):
        """Janelinha: 'substituir' (abre o novo no lugar), 'inserir' (abre como doador) ou None (cancelar)."""
        topo = self.winfo_toplevel()
        win = tk.Toplevel(topo)
        win.title("PDF arrastado")
        win.transient(topo)
        win.resizable(False, False)
        n = len(pdfs)
        nomes = ", ".join(os.path.basename(p) for p in pdfs[:3]) + (f" … (+{n - 3})" if n > 3 else "")
        ttk.Label(win, text=f"{n} PDF(s) arrastado(s): {nomes}\n\nA mesa já tem um PDF aberto. O que fazer?",
                  justify="left", wraplength=esc(460)).pack(anchor="w", padx=16, pady=(14, 8))
        r = {"v": None}

        def fechar(v):
            r["v"] = v
            win.destroy()
        bt = ttk.Frame(win)
        bt.pack(fill="x", padx=16, pady=(4, 14))
        ttk.Button(bt, text="➕ Inserir páginas dele neste PDF", command=lambda: fechar("inserir")).pack(side="left")
        ttk.Button(bt, text="🔁 Substituir (abrir no lugar)", command=lambda: fechar("substituir")).pack(side="left", padx=8)
        ttk.Button(bt, text="Cancelar", command=lambda: fechar(None)).pack(side="right")
        win.protocol("WM_DELETE_WINDOW", lambda: fechar(None))
        win.bind("<Escape>", lambda e: fechar(None))
        win.update_idletasks()
        x = topo.winfo_rootx() + (topo.winfo_width() - win.winfo_reqwidth()) // 2
        y = topo.winfo_rooty() + (topo.winfo_height() - win.winfo_reqheight()) // 3
        win.geometry(f"+{max(0, x)}+{max(0, y)}")
        win.grab_set()
        win.wait_window()
        return r["v"]

    # ── atalhos de teclado (iguais aos do Windows) ───────────────────────────
    ATALHOS_GRUPOS = (
        ("Geral", (
            ("Ctrl+K", "Buscar o que fazer (dividir, girar, numerar…) e executar"),
            ("Ctrl+O", "Abrir um PDF"),
            ("Ctrl+S", "Salvar (como cópia ou por cima, conforme a opção escolhida)"),
            ("Ctrl+Shift+S", "Salvar só a seleção…"),
            ("Ctrl+E", "Enviar o que está na mesa para outra ferramenta"),
            ("Ctrl+Z", "Desfazer (a dica do botão ↶ diz o quê)"),
            ("Ctrl+Y  ou  Ctrl+Shift+Z", "Refazer"),
            ("F1", "Mostrar esta lista"),
        )),
        ("Páginas  (clique nas miniaturas antes)", (
            ("Delete", "Remover as páginas selecionadas"),
            ("R  /  Shift+R  /  Ctrl+R", "Girar 90° à direita  /  à esquerda  /  180°"),
            ("Ctrl+D", "Multiplicar (repetir) as páginas selecionadas"),
            ("C", "Dividir: cortar depois da página selecionada (ou tirar o corte)"),
            ("B", "Inserir página em branco depois da seleção"),
            ("I", "Inserir páginas de outro PDF depois da seleção"),
            ("E", "Editar a página (omitir, mover, recortar, trocar texto)"),
            ("N", "Anotar a página (texto, carimbo, assinatura)"),
            ("M", "Numerar / carimbar / papel timbrado"),
            ("Enter", "Ver a página selecionada em tamanho grande"),
            ("F2", "Renomear a parte selecionada (nome do arquivo que será salvo)"),
            ("F3", "Nomear todas as partes de uma vez (padrão, 1ª linha de texto, marcador, lista)"),
        )),
        ("Seleção e navegação", (
            ("Ctrl+A", "Selecionar todas as páginas"),
            ("Esc", "Limpar a seleção"),
            ("← → ↑ ↓", "Mover a seleção entre as páginas  (Shift = estender a seleção)"),
            ("Home / End", "Ir para a primeira / última página  (Shift = selecionar até lá)"),
            ("Page Up / Page Down", "Rolar as miniaturas"),
            ("Ctrl + roda do mouse", "Aumentar / diminuir as miniaturas"),
        )),
        ("No programa todo", (
            ("Ctrl+B", "Recolher / abrir o menu lateral"),
            ("Ctrl+H", "Ocultar / mostrar a parte de cima (cadastro e botões)"),
            ("Ctrl + / Ctrl −  /  Ctrl 0", "Aumentar / diminuir / restaurar o tamanho do programa"),
            ("F11", "Tela cheia"),
            ("Shift + clique numa ferramenta do menu", "Abre a ferramenta já com o que está na mesa"),
        )),
    )
    ATALHOS = tuple(par for _g, itens in ATALHOS_GRUPOS for par in itens)

    def mostrar_atalhos(self):
        """Janela com todos os atalhos (os da mesa e os do programa), agrupados e fáceis de ler."""
        topo = self.winfo_toplevel()
        win = tk.Toplevel(topo)
        win.title("Atalhos do teclado")
        win.transient(topo)
        win.geometry(f"{esc(780)}x{esc(620)}")
        ttk.Label(win, text="Atalhos do teclado", style="Titulo.TLabel").pack(anchor="w", padx=16, pady=(14, 0))
        ttk.Label(win, text="Dica: Ctrl+K abre a busca — digite o que quer fazer e a ação abre na hora.",
                  style="Suave.TLabel").pack(anchor="w", padx=16, pady=(0, 8))
        corpo = ttk.Frame(win)
        corpo.pack(fill="both", expand=True, padx=16)
        tv = ttk.Treeview(corpo, columns=("tecla", "acao"), show="headings", selectmode="none")
        tv.heading("tecla", text="Atalho")
        tv.heading("acao", text="O que faz")
        tv.column("tecla", width=esc(240), anchor="w", stretch=False)
        tv.column("acao", width=esc(480), anchor="w")
        sb = ttk.Scrollbar(corpo, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        tv.pack(side="left", fill="both", expand=True)
        tv.tag_configure("grupo", font=(FONTE, 10, "bold"), foreground=_c("suave", "#6b7280"))
        for grupo, itens in self.ATALHOS_GRUPOS:
            tv.insert("", "end", values=(grupo, ""), tags=("grupo",))
            for k, d in itens:
                tv.insert("", "end", values=(k, d))
        ttk.Button(win, text="Fechar", command=win.destroy).pack(anchor="e", padx=16, pady=10)
        win.bind("<Escape>", lambda e: win.destroy())
        win.bind("<Return>", lambda e: win.destroy())

    # ── paleta de comandos (Ctrl+K): tudo o que a mesa sabe fazer, achável por palavra ──
    def abrir_paleta(self, texto=""):
        app = self.winfo_toplevel()
        if hasattr(app, "abrir_paleta"):
            app.abrir_paleta(texto)
        else:
            messagebox.showinfo("Buscar ação", "A busca de ações funciona dentro do Central PDF.", parent=app)

    def _girar_180(self):
        self.girar(180)

    def _focar_mb(self):
        """Dividir por tamanho: leva o cursor ao campo “Limite por parte” (e põe um valor se estiver 0)."""
        try:
            if not float(self.var_mb.get() or 0):
                self.var_mb.set(5.0)
        except (tk.TclError, ValueError):
            self.var_mb.set(5.0)
        try:
            self.sp_mb.focus_set()
            self.sp_mb.selection_range(0, "end")
        except Exception:
            pass
        self._toast("✂ Dividir por tamanho: ajuste o limite (MB) em “Partes” — cada parte leva o máximo de páginas que couber.", 6000)

    def _focar_compressao(self):
        try:
            self.cb_comp.focus_set()
            self.cb_comp.event_generate("<Button-1>")
        except Exception:
            pass
        self._toast("Escolha o nível de compressão em “Partes”: reduz o peso das imagens ao salvar.", 6000)

    def _add_camada(self, tipo):
        self.abrir_camadas()
        jan = getattr(self, "_jan_camadas", None)
        if jan is not None and jan.winfo_exists():
            jan.adicionar(tipo)

    def comandos(self):
        """Todas as ações da mesa para a paleta: lista de dicts
        {id, titulo, grupo, atalho, palavras, acao, req}. req: 'pdf' (precisa de PDF aberto) | 'sel' (e de páginas selecionadas) | ''."""
        C = []

        def c(id_, titulo, grupo, acao, atalho="", palavras="", req=""):
            C.append({"id": id_, "titulo": titulo, "grupo": grupo, "atalho": atalho, "palavras": palavras, "acao": acao, "req": req})

        c("abrir", "Abrir PDF ou imagem", "Arquivo", self.abrir_dialogo, "Ctrl+O", "abrir carregar arquivo pdf imagem foto jpg")
        c("fechar", "Fechar o PDF", "Arquivo", self.fechar_arquivo, "", "fechar soltar liberar", "pdf")
        c("salvar", "Salvar partes", "Arquivo", self.salvar, "Ctrl+S", "salvar gravar exportar resultado", "pdf")
        c("salvar_sel", "Salvar só a seleção", "Arquivo", self.salvar_selecao, "Ctrl+Shift+S", "salvar selecionadas extrair paginas", "sel")
        c("enviar", "Enviar para outra ferramenta…", "Arquivo", self.enviar_para_ferramenta, "Ctrl+E",
          "enviar converter jpg word excel usar em outra ferramenta transferir", "pdf")
        c("desfazer", "Desfazer", "Editar", self.desfazer, "Ctrl+Z", "desfazer voltar anular")
        c("refazer", "Refazer", "Editar", self.refazer, "Ctrl+Y", "refazer repetir")
        c("sel_todas", "Selecionar todas as páginas", "Selecionar", self.sel_todas, "Ctrl+A", "selecionar todas tudo", "pdf")
        c("sel_nenhuma", "Limpar a seleção", "Selecionar", self.sel_nenhuma, "Esc", "selecionar nenhuma desmarcar limpar", "pdf")
        c("sel_inverter", "Inverter a seleção", "Selecionar", self.sel_inverter, "", "selecionar inverter", "pdf")
        c("sel_impares", "Selecionar páginas ímpares", "Selecionar", lambda: self._sel_paridade(0), "", "selecionar impares 1 3 5", "pdf")
        c("sel_pares", "Selecionar páginas pares", "Selecionar", lambda: self._sel_paridade(1), "", "selecionar pares 2 4 6", "pdf")
        c("sel_intervalo", "Selecionar um intervalo de páginas…", "Selecionar", self.sel_intervalo, "", "selecionar intervalo faixa de ate paginas numeros", "pdf")
        c("sel_texto", "Selecionar páginas que contêm um texto…", "Selecionar", self.sel_texto, "", "selecionar procurar buscar achar palavra nome texto", "pdf")
        c("sel_brancas", "Selecionar páginas em branco", "Selecionar", self.sel_brancas, "", "selecionar brancas vazias", "pdf")
        c("remover", "Remover as páginas selecionadas", "Páginas", self.remover, "Delete", "remover excluir apagar deletar tirar paginas", "sel")
        c("girar_d", "Girar 90° para a direita", "Páginas", lambda: self.girar(90), "R", "girar rotacionar virar direita horario", "sel")
        c("girar_e", "Girar 90° para a esquerda", "Páginas", lambda: self.girar(-90), "Shift+R", "girar rotacionar virar esquerda anti horario", "sel")
        c("girar_180", "Girar 180° (de cabeça para baixo)", "Páginas", lambda: self.girar(180), "Ctrl+R", "girar rotacionar virar cabeca baixo invertida", "sel")
        c("multiplicar", "Multiplicar (repetir) as páginas selecionadas…", "Páginas", self.multiplicar, "Ctrl+D", "multiplicar duplicar repetir copiar clonar", "sel")
        c("branca", "Inserir página em branco depois da seleção", "Páginas", self.em_branco, "B", "pagina em branco vazia inserir acrescentar", "pdf")
        c("branca_imp", "Página em branco depois de cada ímpar (frente e verso)", "Páginas", self.em_branco_impares, "",
          "pagina em branco impares frente verso", "pdf")
        c("inserir", "Inserir páginas de outro PDF…", "Páginas", self.inserir_de_outro, "I", "inserir juntar incluir pdf outro trazer adicionar", "pdf")
        c("substituir", "Substituir páginas por páginas de outro PDF…", "Páginas", self.substituir, "", "substituir trocar pdf outro", "sel")
        c("editar", "Editar a página (omitir, mover, recortar, trocar texto)", "Páginas", self.editar_pagina, "E",
          "editar pagina omitir apagar trecho mover copiar trocar texto recortar escaneado", "sel")
        c("anotar", "Anotar: escrever texto, carimbo ou assinatura", "Páginas", self.anotar, "N",
          "anotar escrever texto carimbo assinatura aprovado data imagem", "sel")
        c("ampliar", "Ver a página em tamanho grande", "Páginas", self._tecla_ver, "Enter", "ver ampliar zoom grande abrir pagina", "sel")
        c("cortar", "Dividir: cortar depois da página selecionada", "Dividir", self.alternar_corte_sel, "C",
          "dividir cortar partir separar fatiar parte depois pagina corte", "sel")
        c("cortar_n", "Dividir a cada N páginas…", "Dividir", self.cortar_a_cada, "", "dividir cortar a cada n paginas partes blocos lote fatiar", "pdf")
        c("dividir_meio", "Dividir ao meio (2 partes iguais)", "Dividir", self.dividir_ao_meio, "", "dividir ao meio metade duas partes dois pedacos partir meio", "pdf")
        c("dividir_iguais", "Dividir em N partes iguais…", "Dividir", self.dividir_em_n_partes, "",
          "dividir em partes iguais n partes tres quatro pedacos mesmo tamanho igual", "pdf")
        c("dividir_marc", "Dividir pelos marcadores do PDF", "Dividir", self.dividir_por_marcadores, "",
          "dividir marcadores sumario indice capitulos bookmarks titulos nomes partes", "pdf")
        c("dividir_texto", "Dividir antes das páginas que contêm um texto…", "Dividir", self.dividir_por_texto, "",
          "dividir por texto palavra nome contrato pilha cada documento nova parte cabecalho", "pdf")
        c("nomear_partes", "Nomear as partes (todas de uma vez)…", "Dividir", self.nomear_partes, "F3",
          "nomear renomear nomes partes arquivos padrao titulo primeira linha lista colar", "pdf")
        c("dividir_mb", "Dividir por tamanho (limite de MB)", "Dividir", self._focar_mb, "",
          "dividir partir tamanho mb megas limite tribunal peso upload protocolo", "pdf")
        c("limpar_cortes", "Limpar todos os cortes", "Dividir", self.limpar_cortes, "", "limpar cortes remover divisoes desfazer partes", "pdf")
        c("juntar_partes", "Juntar as partes selecionadas", "Dividir", self.juntar_partes, "", "juntar partes unir lista", "pdf")
        c("nomear_lista", "Dar nome às partes por uma lista (códigos e cadastro)…", "Dividir", self.nomear_por_lista, "",
          "nomear nomes partes lista renomear colar codigo cadastro planilha re", "pdf")
        c("renomear_parte", "Renomear a parte selecionada", "Dividir", self.renomear_parte, "F2", "renomear nome parte arquivo", "pdf")
        c("num_fls", "Numerar folhas (fls. 1, 2, 3…)", "Marcas", lambda: self._add_camada("numerar"), "",
          "numerar numeracao folhas fls paginas processo protocolo", "pdf")
        c("bates", "Numeração Bates (PROC-000001)", "Marcas", lambda: self._add_camada("bates"), "", "bates numerar identificador processo", "pdf")
        c("carimbo", "Carimbo ou marca d'água", "Marcas", lambda: self._add_camada("carimbo"), "",
          "carimbo marca dagua copia confidencial rascunho texto inclinado", "pdf")
        c("timbre", "Papel timbrado", "Marcas", lambda: self._add_camada("timbre"), "", "papel timbrado timbre cabecalho logo letterhead", "pdf")
        c("camadas", "Numerar / carimbar / timbrar (todas as opções)", "Marcas", self.abrir_camadas, "M", "numerar carimbar timbrar marcas", "pdf")
        if ocultar_dados is not None:
            c("ocultar", "Ocultar dados sensíveis (CPF, valores, nomes…)", "Marcas", self._alternar_oc, "",
              "ocultar esconder tarjar tarja censurar cpf rg valores nomes sigilo lgpd", "pdf")
        c("higienizar", "Higienizar ao salvar (tirar metadados, comentários…)", "Marcas", self._alternar_hig, "",
          "higienizar limpar metadados comentarios anexos javascript sanitizar", "pdf")
        c("comprimir", "Reduzir o tamanho do arquivo (compressão)", "Dividir", self._focar_compressao, "",
          "comprimir reduzir diminuir tamanho peso compressao leve imagens mb", "pdf")
        c("ver_mais", "Miniaturas maiores", "Ver", lambda: self._tamanho(+1), "Ctrl + roda", "miniaturas maiores aumentar zoom ver")
        c("ver_menos", "Miniaturas menores", "Ver", lambda: self._tamanho(-1), "Ctrl + roda", "miniaturas menores diminuir zoom ver")
        c("atalhos", "Mostrar os atalhos do teclado", "Ajuda", self.mostrar_atalhos, "F1", "atalhos teclado ajuda teclas")
        return C

    def _alternar_hig(self):
        self.var_hig.set(not self.var_hig.get())
        self._toast("🧹 Higienizar ao salvar: " + ("LIGADO" if self.var_hig.get() else "desligado") +
                    " (opções em “Mais opções” do quadro Salvar).")

    def _ligar_atalhos(self):
        def f(nome):
            return lambda e: (getattr(self, nome)(), "break")[1]
        for w in (self.cv, self.tv):                          # vale com o foco nas miniaturas ou na lista de partes
            w.bind("<F2>", self.renomear_parte)
            w.bind("<Control-s>", f("salvar"))
            w.bind("<Control-S>", f("salvar_selecao"))
            w.bind("<Control-o>", f("abrir_dialogo"))
            w.bind("<Control-z>", f("desfazer"))
            w.bind("<Control-y>", f("refazer"))
            w.bind("<Control-Z>", f("refazer"))
            w.bind("<Delete>", f("remover"))
        self.cv.bind("<Control-a>", f("sel_todas"))
        self.cv.bind("<Left>", lambda e: self._tecla_nav(e, -1, 0))
        self.cv.bind("<Right>", lambda e: self._tecla_nav(e, +1, 0))
        self.cv.bind("<Up>", lambda e: self._tecla_nav(e, 0, -1))
        self.cv.bind("<Down>", lambda e: self._tecla_nav(e, 0, +1))
        self.cv.bind("<Home>", lambda e: self._tecla_extremo(e, True))
        self.cv.bind("<End>", lambda e: self._tecla_extremo(e, False))
        self.cv.bind("<Prior>", lambda e: self._tecla_pagina(-1))
        self.cv.bind("<Next>", lambda e: self._tecla_pagina(+1))
        self.cv.bind("<Return>", lambda e: self._tecla_ver())
        self.cv.bind("<Escape>", lambda e: self.sel_nenhuma())    # sem "break": a tela cheia do Editor PDF também sai

        def letra(nome, *args):
            """Atalho de uma letra só (sem Ctrl/Alt): vale com as miniaturas em foco."""
            def _f(e):
                if e.state & 0x4 or e.state & 0x20000:
                    return None
                getattr(self, nome)(*args)
                return "break"
            return _f
        for tecla, nome, args in (("r", "girar", (90,)), ("R", "girar", (-90,)), ("c", "alternar_corte_sel", ()),
                                  ("b", "em_branco", ()), ("i", "inserir_de_outro", ()), ("e", "editar_pagina", ()),
                                  ("n", "anotar", ()), ("m", "abrir_camadas", ())):
            self.cv.bind(f"<Key-{tecla}>", letra(nome, *args))
        for w in (self.cv, self.tv):
            w.bind("<Control-r>", f("_girar_180"))
            w.bind("<Control-d>", f("multiplicar"))
            w.bind("<Control-e>", f("enviar_para_ferramenta"))
            w.bind("<F1>", f("mostrar_atalhos"))
            w.bind("<F3>", f("nomear_partes"))

    def ligar_atalhos_globais(self, janela):
        """Para uma janela só da mesa (Editor PDF): os atalhos principais valem com o foco em qualquer lugar,
        menos digitando num campo de texto."""
        def livre():
            try:
                w = janela.focus_get()
            except Exception:
                return True
            return not isinstance(w, (tk.Entry, ttk.Entry, tk.Text, ttk.Spinbox, ttk.Combobox, tk.Listbox))

        def f(nome):
            return lambda e: ((getattr(self, nome)(), "break")[1] if livre() else None)
        janela.bind("<F2>", lambda e: self.renomear_parte() if livre() else None)
        janela.bind("<Control-s>", f("salvar"))
        janela.bind("<Control-S>", f("salvar_selecao"))
        janela.bind("<Control-o>", f("abrir_dialogo"))
        janela.bind("<Control-z>", f("desfazer"))
        janela.bind("<Control-y>", f("refazer"))
        janela.bind("<Control-Z>", f("refazer"))

    def _cursor_atual(self):
        cur = getattr(self, "_cursor_sel", None)
        if cur is not None and cur in self.sel:
            return cur
        if self._ancora is not None and self._ancora < len(self.itens):
            return self._ancora
        return min(self.sel) if self.sel else None

    def _ir_para(self, novo, estender):
        if estender and self._ancora is not None and self._ancora < len(self.itens):
            a, b = sorted((self._ancora, novo))
            self.sel = set(range(a, b + 1))
        else:
            self.sel = {novo}
            self._ancora = novo
        self._cursor_sel = novo
        self._redesenhar()
        self._mostrar(novo)

    def _tecla_nav(self, ev, dx, dy):
        n = len(self.itens)
        if not n:
            return "break"
        cur = self._cursor_atual()
        novo = 0 if cur is None else max(0, min(n - 1, cur + dx + dy * max(1, self._cols)))
        self._ir_para(novo, bool(ev.state & 0x1))
        return "break"

    def _tecla_extremo(self, ev, inicio):
        if self.itens:
            self._ir_para(0 if inicio else len(self.itens) - 1, bool(ev.state & 0x1))
        return "break"

    def _tecla_pagina(self, sentido):
        self.cv.yview_scroll(sentido, "pages")
        self._agendar_fila()
        return "break"

    def _tecla_ver(self):
        if self.sel:
            self.ver(min(self.sel))
        return "break"

    def _confirmar_descartar(self):
        if self.itens and self.modificado:
            return messagebox.askyesno("Mesa visual", "Há alterações que ainda não foram salvas.\nAbrir outro PDF mesmo assim?",
                                       parent=self.winfo_toplevel())
        return True

    def abrir_dialogo(self):
        ini = os.path.dirname(self.arquivo) if self.arquivo else None
        ps = filedialog.askopenfilenames(parent=self.winfo_toplevel(), initialdir=ini, filetypes=TIPOS_ENTRADA)
        if len(ps) == 1:
            if self._confirmar_descartar():
                self.abrir(ps[0])
        elif ps:                                          # vários: ordenar / juntar / inserir
            msg = self.receber_arquivos(list(ps))
            try:
                self.lbl_status.config(text="📥 " + msg)
            except Exception:
                pass

    def abrir(self, caminho):
        original = self._original_de(caminho)            # se veio de uma imagem já convertida, mostra/guarda o nome da imagem
        try:
            caminho_pdf = self._para_pdf(caminho)         # imagem → PDF temporário
            doc = fitz.open(caminho_pdf)
            if doc.needs_pass:
                raise ValueError("O PDF tem senha — remova a senha antes.")
            n = len(doc)
        except Exception as e:
            messagebox.showerror("Abrir PDF", f"Não consegui abrir:\n{e}", parent=self.winfo_toplevel())
            return
        original = caminho if caminho_pdf != caminho else original
        self._fechar_docs()
        self._docs = {0: doc}
        self.arquivo = original                          # (imagem: o original; a mesa trabalha na cópia em PDF)
        self.fontes = [caminho_pdf]
        caminho = original
        self._prox_id = 1
        self.itens = [self._novo_item(0, i) for i in range(n)]
        self.sel, self._ancora = set(), None
        self._desfazer, self._refazer = [], []
        self.camadas = []
        self._cache.clear()
        self.modificado = False
        self._nomes = {}
        self.var_arquivo.set(f"{os.path.basename(caminho)}  ·  {n} página(s)")
        self._registrar_recente(caminho)
        self.var_base.set(nome_seguro(os.path.splitext(os.path.basename(caminho))[0]))
        if not self.var_mesma.get() and (not self.var_saida.get().strip() or not os.path.isdir(self.var_saida.get().strip())):
            self.var_saida.set(os.path.dirname(caminho))
        self._atualizar_mesma_pasta()
        self.cv.yview_moveto(0)
        self._redesenhar()
        self._agendar_partes(rapido=True)

    # ── pasta de saída: própria ou a mesma do PDF ────────────────────────────
    def _atualizar_mesma_pasta(self):
        """Liga/desliga “Salvar na mesma pasta do PDF”: ligado, o campo mostra (e trava) a pasta do PDF aberto; desligado, volta a
        pasta que a pessoa tinha escolhido."""
        ligado = self.var_mesma.get()
        mostrando = getattr(self, "_mostrando_mesma", False)
        if ligado:
            if not mostrando:
                self._saida_propria = self.var_saida.get()
            self._mostrando_mesma = True
            self.var_saida.set(os.path.dirname(self.arquivo) if self.arquivo else "")
        else:
            if mostrando:
                self.var_saida.set(self._saida_propria or (os.path.dirname(self.arquivo) if self.arquivo else ""))
            self._mostrando_mesma = False
        estado = "disabled" if ligado else "normal"
        try:
            self.ent_saida.config(state=estado)
            self.btn_saida.config(state=estado)
        except Exception:
            pass

    def _pasta_saida(self):
        """Onde gravar: a pasta do PDF aberto (se a opção estiver ligada) ou a pasta de saída escolhida."""
        if self.var_mesma.get() and self.arquivo:
            return os.path.dirname(self.arquivo)
        return self.var_saida.get().strip() or os.path.dirname(self.arquivo or "")

    def _novo_item(self, f, p, rot=0, branca=None, corte=False):
        it = {"id": self._prox_id, "f": f, "p": p, "rot": rot, "branca": branca, "corte": corte}
        self._prox_id += 1
        return it

    def fechar_arquivo(self):
        """Fecha o(s) PDF(s) da mesa e deixa a mesa vazia (o programa continua aberto; os arquivos ficam livres)."""
        if not self.itens and not self.arquivo:
            return
        if self.itens and self.modificado:
            if not messagebox.askyesno("Fechar PDF", "Há alterações que ainda não foram salvas.\nFechar o PDF mesmo assim?",
                                       parent=self.winfo_toplevel()):
                return
        self._fechar_docs()
        self.arquivo = None
        self._atualizar_mesma_pasta()
        self.fontes = []
        self.itens = []
        self.camadas = []
        self.sel, self._ancora = set(), None
        self._desfazer, self._refazer = [], []
        self._cache.clear()
        self._ids_img = {}
        self.modificado = False
        self._nomes = {}
        self._partes = []
        self.var_base.set("")
        self.var_arquivo.set("Nenhum arquivo aberto")
        self.cv.yview_moveto(0)
        self._redesenhar()
        self._agendar_partes(rapido=True)

    def _fechar_docs(self):
        for d in self._docs.values():
            try:
                d.close()
            except Exception:
                pass
        self._docs = {}

    def _doc(self, f):
        if f not in self._docs:
            self._docs[f] = fitz.open(self.fontes[f])
        return self._docs[f]

    def _indice_fonte(self, caminho):
        if caminho in self.fontes:
            return self.fontes.index(caminho)
        self.fontes.append(caminho)
        return len(self.fontes) - 1

    def obter_config(self):
        return {"saida": (self._saida_propria if self.var_mesma.get() else self.var_saida.get()), "mesma_pasta": bool(self.var_mesma.get()),
                "mb": self.var_mb.get(), "calc": self.var_calc.get(), "tam": self.idx_tam,
                "compressao": self.var_comp.get(), "recentes": list(self._recentes),
                "planilha_nomes": self.var_planilha.get(),
                "oc_campos": [k for k, v in self.var_oc_campos.items() if v.get()], "oc_alvo": self.var_oc_alvo.get(),
                "oc_modo": self.var_oc_modo.get(), "oc_ocr": bool(self.var_oc_ocr.get()), "oc_extra": self.var_oc_extra.get(),
                "oc_aberto": bool(self.var_oc_aberto.get()),
                "hig_ligado": bool(self.var_hig.get()), "hig_opcoes": dict(self.hig_opcoes)}

    # ── histórico de arquivos recentes ───────────────────────────────────────
    def _registrar_recente(self, caminho):
        caminho = os.path.abspath(caminho)
        self._recentes = [caminho] + [p for p in self._recentes if os.path.normcase(p) != os.path.normcase(caminho)]
        del self._recentes[15:]

    def _montar_menu_recentes(self):
        m = self.menu_recentes
        m.delete(0, "end")
        existentes = [p for p in self._recentes if os.path.isfile(p)]
        if not existentes:
            m.add_command(label="(nenhum arquivo recente)", state="disabled")
        for p in existentes:
            pasta = os.path.dirname(p)
            m.add_command(label=f"{os.path.basename(p)}      —  …{pasta[-40:]}", command=lambda p=p: self._abrir_recente(p))
        m.add_separator()
        m.add_command(label="🧹 Limpar o histórico", command=lambda: setattr(self, "_recentes", []))

    def _abrir_recente(self, caminho):
        if not os.path.isfile(caminho):
            messagebox.showinfo("Recentes", "Esse arquivo não existe mais.", parent=self.winfo_toplevel())
            return
        if self._confirmar_descartar():
            self.abrir(caminho)

    # ── desfazer / refazer ───────────────────────────────────────────────────
    def _snap(self, rotulo=""):
        """Foto do estado da mesa (páginas, seleção e camadas) + o nome da ação que vai mexer nele."""
        return ([dict(i) for i in self.itens], set(self.sel), [dict(c) for c in self.camadas], rotulo, dict(self._nomes))

    def _push(self, nome=None):
        """Guarda o estado atual ANTES de uma alteração. Sem `nome`, usa o nome da operação que chamou (ROTULOS_ACAO)."""
        if nome is None:
            try:
                nome = ROTULOS_ACAO.get(sys._getframe(1).f_code.co_name, "Alteração")
            except Exception:
                nome = "Alteração"
        self._desfazer.append(self._snap(nome))
        del self._desfazer[:-100]
        self._refazer.clear()
        self.modificado = True
        self._atualizar_desfazer_ui()

    def _restaurar(self, snap):
        self.itens, self.sel, self.camadas = snap[0], snap[1], snap[2]
        if len(snap) > 4:
            self._nomes = dict(snap[4])                    # nomes das partes também voltam
        self.modificado = True
        jan = getattr(self, "_jan_camadas", None)
        if jan is not None:
            try:
                if jan.winfo_exists():
                    jan._atualizar()
            except Exception:
                pass

    def desfazer(self, passos=1):
        """Volta `passos` ações (1 = só a última)."""
        feitos, nomes = 0, []
        while self._desfazer and feitos < passos:
            snap = self._desfazer.pop()
            self._refazer.append(self._snap(snap[3]))
            self._restaurar(snap)
            nomes.append(snap[3])
            feitos += 1
        if feitos:
            self._depois_de_mudar()
            self._toast("↶ Desfeito: " + (nomes[0] if feitos == 1 else f"{feitos} ações (até “{nomes[-1]}”)"))
        else:
            self._toast("Nada para desfazer.")
        self._atualizar_desfazer_ui()

    def refazer(self):
        if not self._refazer:
            self._toast("Nada para refazer.")
            return
        snap = self._refazer.pop()
        self._desfazer.append(self._snap(snap[3]))
        self._restaurar(snap)
        self._depois_de_mudar()
        self._toast("↷ Refeito: " + snap[3])
        self._atualizar_desfazer_ui()

    def _atualizar_desfazer_ui(self):
        """Liga/desliga ↶ ↷ e escreve na dica o que cada um vai desfazer/refazer."""
        try:
            for btn, dica, pilha, verbo, atalho in ((self.b_desf, self.dica_desf, self._desfazer, "Desfazer", "Ctrl+Z"),
                                                    (self.b_ref, self.dica_ref, self._refazer, "Refazer", "Ctrl+Y")):
                btn.state(["!disabled"] if pilha else ["disabled"])
                dica.t = f"{verbo}: {pilha[-1][3]}  ({atalho})" if pilha else f"Nada para {verbo.lower()}  ({atalho})"
            self.mb_hist.state(["!disabled"] if self._desfazer else ["disabled"])
        except Exception:
            pass

    def _montar_menu_historico(self):
        m = self.menu_hist
        m.delete(0, "end")
        if not self._desfazer:
            m.add_command(label="(nada para desfazer)", state="disabled")
            return
        m.add_command(label="Desfazer até aqui:", state="disabled")
        for k, snap in enumerate(reversed(self._desfazer[-15:]), 1):
            m.add_command(label=f"{k}.  {snap[3]}", command=lambda n=k: self.desfazer(n))

    def _toast(self, texto, ms=3500):
        """Aviso curto na linha de status (volta ao normal depois)."""
        try:
            self.lbl_status.config(text=texto)
            if getattr(self, "_job_toast", None):
                self.after_cancel(self._job_toast)
            self._job_toast = self.after(ms, self._atualizar_status)
        except Exception:
            pass

    def _depois_de_mudar(self):
        self.sel = {p for p in self.sel if p < len(self.itens)}
        self._redesenhar()
        self._agendar_partes()

    # ── operações ────────────────────────────────────────────────────────────
    def _sel_ordenada(self):
        return sorted(self.sel)

    def _exige_selecao(self, msg="Selecione primeiro as páginas (clique nelas)."):
        if not self.sel:
            messagebox.showinfo("Mesa visual", msg, parent=self.winfo_toplevel())
            return False
        return True

    def remover(self):
        if not self.itens or not self._exige_selecao():
            return
        self._push()
        for pos in reversed(self._sel_ordenada()):
            if self.itens[pos].get("corte") and pos > 0:
                self.itens[pos - 1]["corte"] = True               # o corte continua valendo entre as vizinhas
            del self.itens[pos]
        self.sel = set()
        self._ancora = None
        self._depois_de_mudar()

    def girar(self, graus):
        if not self.itens or not self._exige_selecao():
            return
        self._push()
        for pos in self.sel:
            self.itens[pos]["rot"] = (self.itens[pos]["rot"] + graus) % 360
        self._depois_de_mudar()

    def anotar(self):
        if not self.itens or not self._exige_selecao("Selecione a página que quer anotar (clique nela)."):
            return
        JanelaAnotar(self, self._sel_ordenada()[0])

    def editar_pagina(self):
        if not self.itens or not self._exige_selecao("Selecione a página que quer editar (clique nela)."):
            return
        JanelaEditar(self, self._sel_ordenada()[0])

    def _aplicar_edicao(self, pos, edic, recorte):
        if not (0 <= pos < len(self.itens)):
            return
        self._push()
        novo = dict(self.itens[pos])
        for chave, valor in (("edic", edic), ("recorte", recorte)):
            if valor:
                novo[chave] = [dict(e) for e in valor] if chave == "edic" else list(valor)
            else:
                novo.pop(chave, None)
        self.itens[pos] = novo
        self._depois_de_mudar()

    def _aplicar_anotacoes(self, posicoes, anot):
        self._push()
        for p in posicoes:
            if 0 <= p < len(self.itens):
                novo = dict(self.itens[p])
                if anot:
                    novo["anot"] = [dict(a) for a in anot]
                else:
                    novo.pop("anot", None)
                self.itens[p] = novo
        self._depois_de_mudar()

    def multiplicar(self):
        if not self.itens or not self._exige_selecao():
            return
        n = simpledialog.askinteger("Multiplicar", "Quantas vezes cada página selecionada deve aparecer?\n(2 = uma cópia a mais)",
                                    parent=self.winfo_toplevel(), minvalue=1, maxvalue=99, initialvalue=2)
        if not n or n < 2:
            return
        self._push()
        for pos in reversed(self._sel_ordenada()):
            base = self.itens[pos]
            corte = base.get("corte", False)
            base["corte"] = False
            copias = []
            for _ in range(n - 1):
                c = dict(base)
                c["id"] = self._prox_id
                self._prox_id += 1
                copias.append(c)
            copias[-1]["corte"] = corte
            self.itens[pos + 1:pos + 1] = copias
        self.sel = set()
        self._depois_de_mudar()

    # ── ocultar dados (painel retrátil) ──────────────────────────────────────
    def _montar_painel_oc(self):
        p = ttk.LabelFrame(self, text=" 🙈 Ocultar dados sensíveis ")
        self._pn_oc = p
        l1 = ttk.Frame(p)
        l1.pack(fill="x", padx=8, pady=(4, 0))
        ttk.Label(l1, text="Onde:").pack(side="left")
        ttk.Radiobutton(l1, text="em todas as páginas", value="todas", variable=self.var_oc_alvo).pack(side="left", padx=6)
        ttk.Radiobutton(l1, text="só nas selecionadas", value="selecionadas", variable=self.var_oc_alvo).pack(side="left", padx=6)
        ttk.Label(l1, text="     Como:").pack(side="left")
        r1 = ttk.Radiobutton(l1, text="tarja preta", value="preto", variable=self.var_oc_modo)
        r1.pack(side="left", padx=6)
        r2 = ttk.Radiobutton(l1, text="apagar (deixar em branco)", value="branco", variable=self.var_oc_modo)
        r2.pack(side="left", padx=6)
        _Dica(r1, "O texto e a imagem por baixo são REMOVIDOS do PDF ao salvar (não dá para copiar o que estava escondido).")
        _Dica(r2, "Igual à tarja, mas a área fica branca em vez de preta.")
        c = ttk.Checkbutton(l1, text="OCR nas páginas escaneadas", variable=self.var_oc_ocr)
        c.pack(side="left", padx=(16, 0))
        _Dica(c, "Páginas sem texto digital (escaneadas) são lidas por OCR para achar os dados. Precisa do Tesseract; mais lento.")
        l2 = ttk.Frame(p)
        l2.pack(fill="x", padx=8, pady=(2, 0))
        for k, chave in enumerate(ocultar_dados.CHAVES_CAMPOS):
            ttk.Checkbutton(l2, text=ocultar_dados.nome_do_campo(chave), variable=self.var_oc_campos[chave]).grid(
                row=k // 5, column=k % 5, sticky="w", padx=8, pady=1)
        l3 = ttk.Frame(p)
        l3.pack(fill="x", padx=8, pady=(2, 6))
        ttk.Label(l3, text="Textos extras (separe por ;):").pack(side="left")
        e = ttk.Entry(l3, textvariable=self.var_oc_extra, width=34)
        e.pack(side="left", padx=6)
        _Dica(e, "Palavras ou frases que também devem sumir (ex.: Confidencial; Empresa X). Não diferencia maiúsculas nem acentos.")
        self.btn_oc_aplicar = ttk.Button(l3, text="🙈 Ocultar agora", command=self.ocultar_agora)
        try:
            self.btn_oc_aplicar.configure(style="Accent.TButton")
        except Exception:
            pass
        self.btn_oc_aplicar.pack(side="left", padx=(6, 2))
        b_tirar = ttk.Button(l3, text="↺ Tirar ocultações", command=self.tirar_ocultacoes)
        b_tirar.pack(side="left", padx=2)
        _Dica(b_tirar, "Remove as tarjas feitas por aqui nas páginas escolhidas (só vale antes de salvar; Ctrl+Z também desfaz).")
        self.btn_oc_cancelar = ttk.Button(l3, text="Cancelar", command=lambda: setattr(self, "_oc_cancelar", True))
        self.lbl_oc = ttk.Label(l3, text="", style="Suave.TLabel")
        self.lbl_oc.pack(side="left", padx=10)

    def _rotular_btn_oc(self):
        if getattr(self, "btn_oc", None) is not None:
            self.btn_oc.config(text="🙈 Ocultar dados ▴" if self.var_oc_aberto.get() else "🙈 Ocultar dados ▾")

    def _alternar_oc(self):
        if ocultar_dados is None:
            return
        abrir = not self.var_oc_aberto.get()
        self.var_oc_aberto.set(abrir)
        if abrir:
            self._pn_oc.pack(fill="x", padx=8, pady=(2, 2), before=self._corpo)
        else:
            self._pn_oc.pack_forget()
        self._rotular_btn_oc()

    def _alvo_oc(self):
        if self.var_oc_alvo.get() == "todas":
            return list(range(len(self.itens)))
        return self._sel_ordenada()

    def _tesseract(self):
        if self._tess_cmd is None:
            try:
                self._tess_cmd = _achar_tesseract() or ""
            except Exception:
                self._tess_cmd = ""
        return self._tess_cmd or None

    def ocultar_agora(self):
        topo = self.winfo_toplevel()
        if ocultar_dados is None or self._oc_job is not None:
            return
        if not self.itens:
            messagebox.showinfo("Ocultar dados", "Abra um PDF primeiro.", parent=topo)
            return
        campos = [k for k, v in self.var_oc_campos.items() if v.get()]
        extra = [x.strip() for x in self.var_oc_extra.get().split(";") if x.strip()]
        if not campos and not extra:
            messagebox.showinfo("Ocultar dados", "Marque o que ocultar (valores, CPF, nomes…) ou digite um texto extra.", parent=topo)
            return
        alvo = self._alvo_oc()
        if not alvo:
            messagebox.showinfo("Ocultar dados", "Selecione as páginas (clique nelas) ou escolha “em todas as páginas”.", parent=topo)
            return
        det = ocultar_dados.Detector(campos=campos, literais=extra)
        erros = det.erros()
        if erros:
            messagebox.showerror("Ocultar dados", "Texto extra inválido:\n" + erros[0], parent=topo)
            return
        self._oc = {"det": det, "fila": list(alvo), "n": len(alvo), "novos": {}, "total": 0, "paginas": 0,
                    "ocr_falhou": 0, "sem_texto": 0, "preto": self.var_oc_modo.get() == "preto", "ocr": bool(self.var_oc_ocr.get())}
        self._oc_cancelar = False
        self.btn_oc_aplicar.config(state="disabled")
        self.btn_oc_cancelar.pack(side="left", padx=2)
        self.lbl_oc.config(text=f"Procurando… 0/{len(alvo)}")
        self._oc_job = self.after(20, self._oc_passo)

    def _oc_passo(self):
        st = self._oc
        if st is None:
            return
        if self._oc_cancelar or not st["fila"]:
            self._oc_fim()
            return
        pos = st["fila"].pop(0)
        try:
            self._oc_pagina(pos)
        except Exception:
            pass
        self.lbl_oc.config(text=f"Procurando… {st['n'] - len(st['fila'])}/{st['n']}")
        self._oc_job = self.after(1, self._oc_passo)

    def _oc_pagina(self, pos):
        """Acha o que ocultar numa página (como ela está agora: com giro e edições) e guarda as tarjas como edições 'omitir'."""
        st = self._oc
        it = self.itens[pos]
        if it.get("branca"):
            return
        base = dict(it)
        base.pop("anot", None)
        base.pop("auto", None)
        base.pop("recorte", None)
        d = montar_doc([base], {it["f"]: self._doc(it["f"])})
        try:
            pg = d[0]
            tem_texto = len(re.sub(r"\W+", "", pg.get_text() or "")) >= 40
            try:
                rects = st["det"].rects_da_pagina(pg, usar_ocr=st["ocr"], tesseract_cmd=self._tesseract())
            except Exception:
                rects = st["det"].rects_texto(pg)
                st["ocr_falhou"] += 1
                if not tem_texto:
                    st["sem_texto"] += 1
            else:
                if not tem_texto and not st["ocr"]:
                    st["sem_texto"] += 1
            W, H = pg.rect.width, pg.rect.height
            edicoes = []
            for r in rects:
                v = fitz.Rect(r) * pg.rotation_matrix                  # coordenadas do PDF → como a página é vista
                v.normalize()
                v = fitz.Rect(v.x0 - 1, v.y0 - 1, v.x1 + 1, v.y1 + 1) & pg.rect
                if v.is_empty or v.width < 1 or v.height < 1:
                    continue
                edicoes.append({"t": "omitir", "r": [v.x0 / W, v.y0 / H, v.x1 / W, v.y1 / H],
                                "fundo": "#000000" if st["preto"] else "#ffffff", "oc": True})
            if edicoes:
                st["novos"][pos] = edicoes
                st["total"] += len(edicoes)
                st["paginas"] += 1
        finally:
            d.close()

    def _oc_fim(self):
        st, self._oc, self._oc_job = self._oc, None, None
        self.btn_oc_cancelar.pack_forget()
        self.btn_oc_aplicar.config(state="normal")
        if st is None:
            return
        if self._oc_cancelar:
            self.lbl_oc.config(text="Cancelado — nada foi alterado.")
            return
        if st["novos"]:
            self._push()
            for pos, novas in st["novos"].items():
                if pos < len(self.itens):
                    novo = dict(self.itens[pos])
                    novo["edic"] = [dict(e) for e in (novo.get("edic") or [])] + novas
                    self.itens[pos] = novo
            self.sel = set()
            self._depois_de_mudar()
        msg = (f"✔ {st['total']} trecho(s) ocultado(s) em {st['paginas']} página(s)." if st["total"]
               else "Nada encontrado nessas páginas.")
        if st["sem_texto"]:
            msg += (f"  ⚠ {st['sem_texto']} página(s) sem texto digital (escaneadas) NÃO foram lidas: "
                    + ("ligue o OCR." if not st["ocr"] else "o OCR (Tesseract) não está disponível neste computador."))
        self.lbl_oc.config(text=msg)

    def tirar_ocultacoes(self):
        if not self.itens:
            return
        alvo = [p for p in self._alvo_oc() if any(e.get("oc") for e in (self.itens[p].get("edic") or []))]
        if not alvo:
            self.lbl_oc.config(text="Não há ocultações nessas páginas.")
            return
        self._push()
        for pos in alvo:
            novo = dict(self.itens[pos])
            resto = [e for e in novo.get("edic", []) if not e.get("oc")]
            if resto:
                novo["edic"] = resto
            else:
                novo.pop("edic", None)
            self.itens[pos] = novo
        self._depois_de_mudar()
        self.lbl_oc.config(text=f"↺ Ocultações removidas de {len(alvo)} página(s).")

    def alternar_corte_sel(self):
        if not self.itens or not self._exige_selecao("Selecione a página DEPOIS da qual quer cortar."):
            return
        alvo = [p for p in self.sel if p < len(self.itens) - 1]
        if not alvo:
            return
        self._push()
        tudo = all(self.itens[p].get("corte") for p in alvo)
        for p in alvo:
            self.itens[p]["corte"] = not tudo
        self._depois_de_mudar()

    def alternar_corte(self, pos):
        if pos >= len(self.itens) - 1:
            return
        self._push()
        self.itens[pos]["corte"] = not self.itens[pos].get("corte")
        self._depois_de_mudar()

    def cortar_a_cada(self):
        if not self.itens:
            return
        n = simpledialog.askinteger("Cortar a cada N páginas", "Cortar a cada quantas páginas?\n(ex.: 3 → partes de 3 páginas)",
                                    parent=self.winfo_toplevel(), minvalue=1, maxvalue=max(1, len(self.itens)), initialvalue=2)
        if not n:
            return
        self._push()
        for i, it in enumerate(self.itens):
            it["corte"] = ((i + 1) % n == 0) and i < len(self.itens) - 1
        self._depois_de_mudar()

    def limpar_cortes(self):
        if not any(i.get("corte") for i in self.itens):
            return
        self._push()
        for it in self.itens:
            it["corte"] = False
        self._depois_de_mudar()

    # ── dividir de forma visual: ao meio, em N partes iguais, pelos marcadores, por texto ──────────────
    def dividir_ao_meio(self):
        self._cortar_em_partes_iguais(2)

    def dividir_em_n_partes(self):
        if len(self.itens) < 2:
            self._toast("Abra um PDF com pelo menos 2 páginas para dividir.")
            return
        n = simpledialog.askinteger("Dividir em partes iguais", "Dividir em quantas partes iguais?\n(ex.: 3 → três partes com o mesmo número de páginas)",
                                    parent=self.winfo_toplevel(), minvalue=2, maxvalue=len(self.itens), initialvalue=3)
        if n:
            self._cortar_em_partes_iguais(n)

    def _cortar_em_partes_iguais(self, n):
        total = len(self.itens)
        if total < 2:
            self._toast("Abra um PDF com pelo menos 2 páginas para dividir.")
            return
        n = max(2, min(int(n), total))
        base, resto = divmod(total, n)
        tamanhos = [base + (1 if k < resto else 0) for k in range(n)]          # as primeiras partes levam a página que sobra
        cortes, acum = set(), 0
        for t in tamanhos[:-1]:
            acum += t
            cortes.add(acum - 1)
        self._push()
        for i, it in enumerate(self.itens):
            it["corte"] = i in cortes
        self._depois_de_mudar()
        self._toast("✂ " + (f"Dividido em {n} partes: " + " + ".join(str(t) for t in tamanhos) + " páginas."))

    def dividir_por_marcadores(self):
        """Corta antes de cada página que é o destino de um marcador de 1º nível do PDF e dá a cada parte o nome do marcador."""
        if not self.itens:
            self._toast("Abra um PDF primeiro.")
            return
        titulos = {}
        for f in range(len(self.fontes)):
            try:
                doc = self._doc(f)
                for nivel, titulo, pg in doc.get_toc(simple=True):
                    if nivel == 1 and 1 <= pg <= len(doc) and (f, pg - 1) not in titulos:
                        titulos[(f, pg - 1)] = titulo
            except Exception:
                continue
        inicios = [i for i, it in enumerate(self.itens) if not it.get("branca") and (it["f"], it["p"]) in titulos]
        if not inicios:
            messagebox.showinfo("Dividir pelos marcadores", "Este PDF não tem marcadores (sumário lateral) de 1º nível.\n\n"
                                "Dica: “Dividir ao meio”, “em N partes iguais” ou “antes das páginas com um texto” funcionam em qualquer PDF.",
                                parent=self.winfo_toplevel())
            return
        self._push()
        corte_antes = {i for i in inicios if i > 0}
        for i, it in enumerate(self.itens):
            it["corte"] = (i + 1) in corte_antes
        novos = {}
        for g in grupos_por_cortes(self.itens):
            it = self.itens[g[0]]
            t = titulos.get((it["f"], it["p"])) if not it.get("branca") else None
            if t:
                nome = nome_seguro(t)
                if nome:
                    novos[self._chave_nome(g)] = nome
        self._nomes.update(novos)
        self._depois_de_mudar()
        self._toast(f"✂ {len(grupos_por_cortes(self.itens))} partes pelos marcadores (nomes = títulos dos marcadores).")

    def _paginas_com_texto(self, texto):
        alvo = _sem_acento(texto.strip())
        achou, sem_texto = set(), 0
        for i, it in enumerate(self.itens):
            if it.get("branca"):
                continue
            txt = self._doc(it["f"])[it["p"]].get_text() or ""
            if not txt.strip():
                sem_texto += 1
            elif alvo in _sem_acento(txt):
                achou.add(i)
        return achou, sem_texto

    def dividir_por_texto(self):
        """Corta ANTES de cada página que contém um texto (ex.: “CONTRATO”, “Nome:”) — cada documento da pilha vira uma parte."""
        if not self.itens:
            self._toast("Abra um PDF primeiro.")
            return
        t = simpledialog.askstring("Dividir por texto", "Começar uma nova parte em cada página que contém o texto:\n"
                                   "(ignora maiúsculas e acentos; só acha texto digital — em escaneadas use antes o OCR)",
                                   parent=self.winfo_toplevel())
        if not t or not t.strip():
            return
        achou, sem_texto = self._paginas_com_texto(t)
        inicios = {i for i in achou if i > 0}
        if not inicios:
            messagebox.showinfo("Dividir por texto", f"Não achei “{t.strip()}” em nenhuma página (além da primeira)."
                                + (f"\n\n{sem_texto} página(s) sem texto digital não foram pesquisadas." if sem_texto else ""),
                                parent=self.winfo_toplevel())
            return
        self._push()
        for i, it in enumerate(self.itens):
            it["corte"] = (i + 1) in inicios
        self._depois_de_mudar()
        self._toast(f"✂ {len(inicios) + 1} partes: nova parte em cada página com “{t.strip()}”.")

    def _pedir_outro_pdf(self, titulo):
        caminho = filedialog.askopenfilename(parent=self.winfo_toplevel(), title=titulo, filetypes=TIPOS_ENTRADA)
        if not caminho:
            return None
        try:
            caminho = self._para_pdf(caminho)               # imagem → PDF temporário
            with fitz.open(caminho) as d:
                total = len(d)
        except Exception as e:
            messagebox.showerror("Abrir PDF", f"Não consegui abrir:\n{e}", parent=self.winfo_toplevel())
            return None
        texto = simpledialog.askstring(
            titulo, f"Quais páginas de “{os.path.basename(caminho)}” ({total} pág.)?\n"
                    "Ex.: 49   ·   3-5, 49   ·   deixe vazio para o PDF inteiro",
            parent=self.winfo_toplevel())
        if texto is None:
            return None
        try:
            idx = parse_paginas(texto, total) if texto.strip() else list(range(total))
        except ValueError as e:
            messagebox.showerror("Páginas", str(e), parent=self.winfo_toplevel())
            return None
        if not idx:
            return None
        f = self._indice_fonte(caminho)
        return [self._novo_item(f, i) for i in idx]

    def inserir_de_outro(self):
        """Abre a janela do PDF doador (lado a lado / na 2ª tela): selecione páginas lá e arraste-as para cá."""
        self.abrir_origem("inserir")

    def substituir(self):
        if self.itens and not self.sel:
            messagebox.showinfo("Substituir", "Primeiro selecione, aqui na mesa, as páginas que serão TROCADAS.\n"
                                "Depois, na janela do PDF doador, selecione as novas e clique em “Substituir”.",
                                parent=self.winfo_toplevel())
        self.abrir_origem("substituir")

    def abrir_origem(self, modo="inserir", caminho=None):
        if not self.itens:
            messagebox.showinfo("Mesa visual", "Abra um PDF primeiro.", parent=self.winfo_toplevel())
            return
        if getattr(self, "_origem", None) is not None and self._origem.winfo_exists():
            if caminho:
                self._origem.abrir(caminho)
            self._origem.lift()
            self._origem.focus_force()
            return
        if not caminho:
            caminho = filedialog.askopenfilename(parent=self.winfo_toplevel(), title="PDF doador (de onde vêm as páginas) — ou imagem",
                                                 filetypes=TIPOS_ENTRADA)
        if not caminho:
            return
        self._origem = JanelaOrigem(self, caminho)

    # ── recebe páginas vindas da janela do doador ──
    def inserir_itens(self, novos, pos):
        if not novos:
            return
        self._push()
        pos = max(0, min(pos, len(self.itens)))
        self.itens[pos:pos] = novos
        self.sel = set(range(pos, pos + len(novos)))
        self._depois_de_mudar()
        self._mostrar(pos)

    def substituir_itens(self, novos):
        if not novos or not self.sel:
            messagebox.showinfo("Substituir", "Selecione, na mesa, as páginas que serão trocadas.", parent=self.winfo_toplevel())
            return False
        self._push()
        posicoes = self._sel_ordenada()
        ini = posicoes[0]
        corte = any(self.itens[p].get("corte") for p in posicoes)
        for p in reversed(posicoes):
            del self.itens[p]
        if corte:
            novos[-1]["corte"] = True
        self.itens[ini:ini] = novos
        self.sel = set(range(ini, ini + len(novos)))
        self._depois_de_mudar()
        self._mostrar(ini)
        return True

    def posicao_por_ponteiro(self, xr, yr):
        """Posição de inserção (0..n) correspondente ao ponteiro (coordenadas da tela); None se não está sobre a mesa."""
        cv = self.cv
        x0, y0 = cv.winfo_rootx(), cv.winfo_rooty()
        if not (x0 <= xr < x0 + cv.winfo_width() and y0 <= yr < y0 + cv.winfo_height()):
            return None
        n = len(self.itens)
        cx, cy = cv.canvasx(xr - x0), cv.canvasy(yr - y0)
        col, lin = int(cx // self._cw), int(cy // self._ch)
        if lin < 0:
            return 0
        col = min(max(col, 0), self._cols - 1)
        i = lin * self._cols + col
        if i >= n:
            return n
        return i + 1 if (cx - col * self._cw) > self._cw / 2 else i

    def mostrar_indicador(self, pos):
        self.cv.delete("indicador")
        if pos is None or not self.itens:
            return
        n = len(self.itens)
        if pos >= n:
            x0, y0 = self._origem_cel(n - 1)
            x = x0 + self._cw - 14
        else:
            x0, y0 = self._origem_cel(pos)
            x = x0 - 3
        self.cv.create_line(x, y0 - 2, x, y0 + self._ch - 4, fill=_c("tira_corte", "#dc2626"), width=4, tags="indicador")

    def autorolar_ponteiro(self, xr, yr):
        cv = self.cv
        x0, y0 = cv.winfo_rootx(), cv.winfo_rooty()
        if x0 <= xr < x0 + cv.winfo_width():
            if y0 <= yr < y0 + 30:
                cv.yview_scroll(-1, "units")
            elif y0 + cv.winfo_height() - 30 < yr <= y0 + cv.winfo_height():
                cv.yview_scroll(1, "units")

    def em_branco_impares(self):
        """Uma página em branco depois de cada ímpar (impressão frente/verso)."""
        if not self.itens:
            messagebox.showinfo("Mesa visual", "Abra um PDF primeiro.", parent=self.winfo_toplevel())
            return
        self._sel_paridade(0)
        self.em_branco()

    def em_branco(self):
        if not self.itens:
            messagebox.showinfo("Mesa visual", "Abra um PDF primeiro.", parent=self.winfo_toplevel())
            return
        self._push()
        posicoes = self._sel_ordenada() or [len(self.itens) - 1]
        for pos in reversed(posicoes):
            ref = self.itens[pos]
            if ref.get("branca"):
                w, h = ref["branca"]
            else:
                r = self._doc(ref["f"])[ref["p"]].rect
                w, h = (r.width, r.height) if ref["rot"] % 180 == 0 else (r.height, r.width)
            novo = self._novo_item(0, 0, branca=(w, h), corte=ref.get("corte", False))
            ref["corte"] = False
            self.itens.insert(pos + 1, novo)
        self.sel = set()
        self._depois_de_mudar()

    # ── seleção ──────────────────────────────────────────────────────────────
    def sel_todas(self):
        self.sel = set(range(len(self.itens)))
        self._redesenhar()

    def sel_nenhuma(self):
        self.sel = set()
        self._redesenhar()

    def sel_inverter(self):
        self.sel = set(range(len(self.itens))) - self.sel
        self._redesenhar()

    def _sel_paridade(self, resto):
        self.sel = {i for i in range(len(self.itens)) if i % 2 == resto}
        self._redesenhar()

    def sel_intervalo(self):
        if not self.itens:
            return
        t = simpledialog.askstring("Selecionar páginas", "Quais páginas?  Ex.: 1, 3-5, 8-, -1 (última)",
                                   parent=self.winfo_toplevel())
        if not t:
            return
        try:
            self.sel = set(parse_paginas(t, len(self.itens)))
        except ValueError as e:
            messagebox.showerror("Selecionar", str(e), parent=self.winfo_toplevel())
            return
        self._redesenhar()
        if self.sel:
            self._mostrar(min(self.sel))

    def sel_texto(self):
        if not self.itens:
            return
        t = simpledialog.askstring("Selecionar por texto", "Selecionar as páginas que contêm o texto:\n"
                                   "(ignora maiúsculas e acentos; só acha texto digital — em escaneadas use antes\n"
                                   "Preparar p/ Protocolo ▸ OCR pesquisável)", parent=self.winfo_toplevel())
        if not t or not t.strip():
            return
        alvo = _sem_acento(t.strip())
        achou, sem_texto = set(), 0
        for i, it in enumerate(self.itens):
            if it.get("branca"):
                continue
            txt = self._doc(it["f"])[it["p"]].get_text() or ""
            if not txt.strip():
                sem_texto += 1
            elif alvo in _sem_acento(txt):
                achou.add(i)
        self.sel = achou
        self._redesenhar()
        msg = f"{len(achou)} página(s) contêm “{t.strip()}”."
        if sem_texto:
            msg += f"  ({sem_texto} sem texto digital não foram pesquisadas)"
        self.lbl_status.config(text=msg)
        if achou:
            self._mostrar(min(achou))

    def sel_brancas(self):
        achou = set()
        for i, it in enumerate(self.itens):
            if it.get("branca"):
                achou.add(i)
                continue
            pg = self._doc(it["f"])[it["p"]]
            if len(re.sub(r"\W+", "", pg.get_text() or "")) <= 3 and not pg.get_images():
                achou.add(i)
        self.sel = achou
        self._redesenhar()
        self.lbl_status.config(text=f"{len(achou)} página(s) em branco (sem texto e sem imagem).")
        if achou:
            self._mostrar(min(achou))

    # ── desenho ──────────────────────────────────────────────────────────────
    def _geom(self):
        self._larg = esc(TAMANHOS[self.idx_tam])
        self._alt = int(self._larg * 1.42)
        self._cw = self._larg + 40
        self._ch = self._alt + 44
        w = max(self.cv.winfo_width(), self._cw)
        self._cols = max(1, w // self._cw)

    def _origem_cel(self, i):
        col, lin = i % self._cols, i // self._cols
        return col * self._cw + 6, lin * self._ch + 6

    def _tamanho(self, delta):
        novo = max(0, min(len(TAMANHOS) - 1, self.idx_tam + delta))
        if novo != self.idx_tam:
            self.idx_tam = novo
            self._cache.clear()
            self._redesenhar()

    def _redesenho_agendado(self):
        if self._job_redesenho:
            try:
                self.after_cancel(self._job_redesenho)
            except Exception:
                pass
        self._job_redesenho = self.after(120, self._redesenhar)

    def _desenhar_vazio(self):
        self.cv.delete("all")
        self.cv.create_text(40, 40, anchor="nw", fill=_c("suave", "#6b7280"), font=(FONTE, 13),
                            text="📄  Arraste um PDF para cá\n\nou clique em “Abrir PDF…”.\n\n"
                                 "Depois: clique nas páginas para selecionar, arraste para reordenar,\n"
                                 "e clique na faixa ✂ entre as páginas (ou em “✂ Dividir”) para dividir o documento em partes —\n"
                                 "cada parte ganha uma cor e uma etiqueta; 2 cliques na etiqueta renomeiam.")

    def _numero_parte(self):
        """Parte (0-based) de cada posição, conforme os cortes."""
        res, parte = [], 0
        for i, it in enumerate(self.itens):
            res.append(parte)
            if it.get("corte") and i < len(self.itens) - 1:
                parte += 1
        return res

    def _redesenhar(self):
        self._job_redesenho = None
        if not self.itens:
            self._ids_img = {}
            self._desenhar_vazio()
            self._atualizar_status()
            return
        self._recalcular_camadas()
        topo = self.cv.yview()[0]
        self._geom()
        self.cv.delete("all")
        self._ids_img = {}
        partes = self._numero_parte()
        tem_cortes = any(i.get("corte") for i in self.itens)
        L, A, cw, ch = self._larg, self._alt, self._cw, self._ch
        infos = self._info_partes() if tem_cortes else []
        self._pills = []
        self._hover_faixa = None
        from tkinter import font as tkfont
        fonte_pill = tkfont.Font(family=FONTE, size=8, weight="bold")
        base_cartao = _c("cartao", "#ffffff")
        for i, it in enumerate(self.itens):
            x0, y0 = self._origem_cel(i)
            sel = i in self.sel
            cor_parte = CORES_PARTE[partes[i] % len(CORES_PARTE)]
            fundo = _c("selecao", "#dbeafe") if sel else (_mistura(base_cartao, cor_parte, 0.11) if tem_cortes else base_cartao)
            self.cv.create_rectangle(x0, y0, x0 + cw - 12, y0 + ch - 6, fill=fundo,
                                     outline=_c("selecao_borda", "#2563eb") if sel else (cor_parte if tem_cortes else _c("pagina_borda", "#cbd5e1")),
                                     width=3 if sel else 1)
            # miniatura (centralizada na caixa L×A)
            chave = self._chave(it)
            foto = self._cache.get(chave)
            if it.get("branca") and not tem_modificacao(it):
                w, h = it["branca"]
                if it["rot"] % 180:
                    w, h = h, w
                z = min(L / w, A / h)
                bw, bh = int(w * z), int(h * z)
                self.cv.create_rectangle(x0 + 4 + (L - bw) // 2, y0 + 4 + (A - bh) // 2, x0 + 4 + (L - bw) // 2 + bw,
                                         y0 + 4 + (A - bh) // 2 + bh, fill=_c("pagina", "#ffffff"), outline=_c("pagina_borda", "#9ca3af"), dash=(3, 3))
                self.cv.create_text(x0 + 4 + L // 2, y0 + 4 + A // 2, text="em\nbranco", fill=_c("suave", "#9ca3af"), font=(FONTE, 9))
            else:
                idimg = self.cv.create_image(x0 + 4 + L // 2, y0 + 4 + A // 2, image=foto if foto else "", anchor="center")
                self._ids_img[i] = idimg
                if not foto:
                    self.cv.create_rectangle(x0 + 4 + L // 6, y0 + 4 + A // 8, x0 + 4 + L - L // 6, y0 + 4 + A - A // 8,
                                             fill=_c("botao_off", "#eef0f5"), outline=_c("borda", "#d1d5db"))
                    self.cv.tag_lower(self.cv.find_all()[-1], idimg)
            # rótulo
            marcas = []
            if it["rot"]:
                marcas.append(f"⟳{it['rot']}°")
            if it.get("anot"):
                marcas.append(f"✍{len(it['anot'])}")
            if it.get("auto"):
                marcas.append("🏷" + (str(len(it["auto"])) if len(it["auto"]) > 1 else ""))
            if it.get("edic") or it.get("recorte"):
                marcas.append("✎" + (f"{len(it['edic'])}" if it.get("edic") else "") + ("✂" if it.get("recorte") else ""))
            if it["f"] != 0 and not it.get("branca"):
                marcas.append("↳" + os.path.splitext(os.path.basename(self.fontes[it["f"]]))[0][:10] + f" p.{it['p'] + 1}")
            elif it["f"] == 0 and not it.get("branca") and it["p"] != i:
                marcas.append(f"orig. {it['p'] + 1}")
            self.cv.create_text(x0 + 6, y0 + A + 10, anchor="nw", text=str(i + 1), font=(FONTE, 10, "bold"),
                                fill=_c("texto", "#1f2937"))
            if marcas:
                self.cv.create_text(x0 + 6, y0 + A + 26, anchor="nw", text="  ".join(marcas), font=(FONTE, 8), fill=_c("suave", "#6b7280"))
            if tem_cortes:
                self.cv.create_rectangle(x0, y0, x0 + 8, y0 + ch - 6, fill=cor_parte, outline="")
                if i == 0 or partes[i] != partes[i - 1]:               # etiqueta da parte: nº e nome (duplo clique renomeia)
                    k = partes[i]
                    nome_k, pos_k = infos[k] if k < len(infos) else ("", [i])
                    xa, xb, ya, yb = x0 + 30, x0 + cw - 34, y0 + A + 7, y0 + A + 26
                    texto = f"{k + 1} · {nome_k}   ({len(pos_k)} pág.)"
                    maxw = xb - xa - 10
                    if fonte_pill.measure(texto) > maxw:
                        texto = f"{k + 1} · {nome_k}"
                    while len(texto) > 2 and fonte_pill.measure(texto) > maxw:
                        texto = texto[:-2].rstrip() + "…"
                    self.cv.create_rectangle(xa, ya, xb, yb, fill=cor_parte, outline="")
                    self.cv.create_text(xa + 5, (ya + yb) // 2, anchor="w", text=texto, font=fonte_pill, fill="#ffffff")
                    self._pills.append((xa, ya, xb, yb, k))
            # faixa de corte
            cortado = bool(it.get("corte")) and i < len(self.itens) - 1
            xs = x0 + cw - 30
            self.cv.create_rectangle(xs, y0 + 1, xs + 18, y0 + ch - 7, fill=_c("tira_corte", "#dc2626") if cortado else _c("tira", "#cbd5e1"), outline="")
            if cortado:
                self.cv.create_text(xs + 9, y0 + ch // 2, text="✂", fill="#ffffff", font=(FONTE, 11, "bold"))
        linhas = (len(self.itens) + self._cols - 1) // self._cols
        self.cv.configure(scrollregion=(0, 0, self._cols * cw + 10, linhas * ch + 20))
        self.cv.yview_moveto(topo)
        self._atualizar_status()
        self._agendar_fila()

    def _chave(self, it):
        return (it["f"], it["p"], it["rot"], self._larg,
                hash(repr((it.get("anot"), it.get("edic"), it.get("recorte"), it.get("auto")))) if tem_modificacao(it) else 0)

    def _atualizar_status(self):
        self._atualizar_desfazer_ui()
        n = len(self.itens)
        if not n:
            self.lbl_status.config(text="")
            return
        partes = len(self._partes) or 1
        self.lbl_status.config(
            text=f"{n} página(s)  ·  {len(self.sel)} selecionada(s)  ·  {partes} parte(s)"
                 + ("   ·   ● alterado (ainda não salvo)" if self.modificado else ""))

    # ── miniaturas (sob demanda) ─────────────────────────────────────────────
    def _agendar_fila(self):
        if getattr(self, "_fila_job", None):
            return
        self._fila_job = self.after(5, self._processar_fila)

    def _visiveis(self):
        if not self.itens:
            return range(0)
        y0 = self.cv.canvasy(0)
        y1 = self.cv.canvasy(self.cv.winfo_height())
        a = max(0, int(y0 // self._ch) * self._cols)
        b = min(len(self.itens), (int(y1 // self._ch) + 1) * self._cols)
        return range(a, b)

    def _processar_fila(self):
        self._fila_job = None
        if not self.itens or not self.winfo_exists():
            return
        vis = self._visiveis()
        alvo = [i for i in vis if i in self._ids_img and self._chave(self.itens[i]) not in self._cache]
        if not alvo:                                           # nada visível faltando: adianta uma tela à frente
            a, b = vis.start, vis.stop
            extra = range(b, min(len(self.itens), b + (b - a)))
            alvo = [i for i in extra if i in self._ids_img and self._chave(self.itens[i]) not in self._cache]
        for i in alvo[:4]:
            it = self.itens[i]
            try:
                foto = self._render(it)
            except Exception:
                foto = None
            if foto is not None:
                self._cache[self._chave(it)] = foto
                if i in self._ids_img:
                    self.cv.itemconfig(self._ids_img[i], image=foto)
        if len(alvo) > 4 or (alvo and not self._todas_visiveis_prontas()):
            self._fila_job = self.after(5, self._processar_fila)

    def _todas_visiveis_prontas(self):
        return all(self._chave(self.itens[i]) in self._cache for i in self._visiveis() if i in self._ids_img)

    def _render(self, it):
        if tem_modificacao(it):                          # mostra também o que foi escrito/editado na página
            d = montar_doc([it], {it["f"]: self._doc(it["f"])} if not it.get("branca") else {})
            try:
                pg = d[0]
                z = min(self._larg / pg.rect.width, self._alt / pg.rect.height)
                pix = pg.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)
                return ImageTk.PhotoImage(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
            finally:
                d.close()
        pg = self._doc(it["f"])[it["p"]]
        r = pg.rect
        dw, dh = (r.width, r.height) if it["rot"] % 180 == 0 else (r.height, r.width)
        z = min(self._larg / dw, self._alt / dh)
        pix = pg.get_pixmap(matrix=fitz.Matrix(z, z).prerotate(it["rot"]), alpha=False)
        im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        return ImageTk.PhotoImage(im)

    # ── mouse ────────────────────────────────────────────────────────────────
    def _em(self, ev):
        """(posição, 'item'|'faixa') sob o mouse, ou (None, None)."""
        if not self.itens:
            return None, None
        cx, cy = self.cv.canvasx(ev.x), self.cv.canvasy(ev.y)
        col, lin = int(cx // self._cw), int(cy // self._ch)
        if col >= self._cols or col < 0 or lin < 0:
            return None, None
        i = lin * self._cols + col
        if i >= len(self.itens):
            return None, None
        local = cx - col * self._cw
        return i, ("faixa" if local >= self._cw - 32 else "item")

    def _pill_em(self, ev):
        """Índice da parte cuja etiqueta (na grade) está sob o mouse, ou None."""
        cx, cy = self.cv.canvasx(ev.x), self.cv.canvasy(ev.y)
        for xa, ya, xb, yb, k in getattr(self, "_pills", []):
            if xa <= cx <= xb and ya <= cy <= yb:
                return k
        return None

    def _mouse_mexeu(self, ev):
        """Passar o mouse na faixa de corte mostra onde vai cortar (e o cursor vira mãozinha)."""
        i, zona = self._em(ev)
        novo = i if (zona == "faixa" and i is not None and i < len(self.itens) - 1) else None
        if self._pill_em(ev) is not None:
            self.cv.config(cursor="hand2")
        elif novo is None and self._hover_faixa is None:
            self.cv.config(cursor="")
        if novo == self._hover_faixa:
            return
        self._hover_faixa = novo
        self.cv.delete("hover_corte")
        if novo is None:
            if self._pill_em(ev) is None:
                self.cv.config(cursor="")
            return
        self.cv.config(cursor="hand2")
        x0, y0 = self._origem_cel(novo)
        xs = x0 + self._cw - 30
        cortado = bool(self.itens[novo].get("corte"))
        self.cv.create_rectangle(xs, y0 + 1, xs + 18, y0 + self._ch - 7, fill=_c("selecao_borda", "#2563eb"), outline="", tags="hover_corte")
        self.cv.create_text(xs + 9, y0 + self._ch // 2, text="✕" if cortado else "✂", fill="#ffffff", font=(FONTE, 11, "bold"), tags="hover_corte")

    def _apertou(self, ev):
        self.cv.focus_set()
        k_pill = self._pill_em(ev)
        if k_pill is not None:                         # clique na etiqueta de uma parte: seleciona as páginas dela
            infos = self._info_partes()
            if k_pill < len(infos):
                self.sel = set(infos[k_pill][1])
                self._ancora = min(self.sel)
                self._arrasto = None
                self._redesenhar()
            return
        i, zona = self._em(ev)
        if i is None:
            if not (ev.state & 0x5):
                self.sel = set()
                self._redesenhar()
            return
        if zona == "faixa":
            self.alternar_corte(i)
            return
        ctrl, shift = bool(ev.state & 0x4), bool(ev.state & 0x1)
        if shift and self._ancora is not None:
            a, b = sorted((self._ancora, i))
            self.sel = (self.sel | set(range(a, b + 1))) if ctrl else set(range(a, b + 1))
        elif ctrl:
            self.sel ^= {i}
            self._ancora = i
        else:
            if i not in self.sel:
                self.sel = {i}
            self._ancora = i
        self._arrasto = {"i": i, "x": ev.x, "y": ev.y, "movendo": False, "alvo": None, "ctrl": ctrl or shift}
        self._redesenhar()

    def _moveu(self, ev):
        a = self._arrasto
        if not a:
            return
        if not a["movendo"] and abs(ev.x - a["x"]) + abs(ev.y - a["y"]) > 8:
            a["movendo"] = True
            self.cv.config(cursor="fleur")
        if not a["movendo"]:
            return
        h = self.cv.winfo_height()
        if ev.y < 30:
            self.cv.yview_scroll(-1, "units")
        elif ev.y > h - 30:
            self.cv.yview_scroll(1, "units")
        i, _z = self._em(ev)
        self.cv.delete("indicador")
        if i is None:
            a["alvo"] = None
            return
        cx = self.cv.canvasx(ev.x)
        col = i % self._cols
        depois = (cx - col * self._cw) > self._cw / 2
        j = i + 1 if depois else i
        a["alvo"] = j
        x0, y0 = self._origem_cel(i)
        x = x0 + (self._cw - 14 if depois else -3)
        self.cv.create_line(x, y0 - 2, x, y0 + self._ch - 4, fill=_c("tira_corte", "#dc2626"), width=4, tags="indicador")

    def _soltou(self, ev):
        a, self._arrasto = self._arrasto, None
        self.cv.config(cursor="")
        self.cv.delete("indicador")
        if not a:
            return
        if a["movendo"]:
            if a["alvo"] is not None:
                self._mover(a["alvo"])
        elif not a["ctrl"]:
            if len(self.sel) > 1 and a["i"] in self.sel:
                self.sel = {a["i"]}                    # clique simples numa página já selecionada: só ela
                self._redesenhar()

    def _mover(self, destino):
        posicoes = self._sel_ordenada()
        if not posicoes:
            return
        antes = sum(1 for p in posicoes if p < destino)
        if destino in range(posicoes[0], posicoes[-1] + 2) and posicoes == list(range(posicoes[0], posicoes[-1] + 1)):
            return                                    # soltou no mesmo lugar
        self._push()
        bloco = [self.itens[p] for p in posicoes]
        resto = [it for k, it in enumerate(self.itens) if k not in set(posicoes)]
        ponto = destino - antes
        self.itens = resto[:ponto] + bloco + resto[ponto:]
        self.sel = set(range(ponto, ponto + len(bloco)))
        self._depois_de_mudar()

    def _duplo(self, ev):
        k_pill = self._pill_em(ev)
        if k_pill is not None:
            self._renomear_na_grade(k_pill)
            return
        i, zona = self._em(ev)
        if i is not None and zona == "item":
            self.ver(i)

    def _roda(self, ev):
        if ev.state & 0x4:
            self._tamanho(+1 if ev.delta > 0 else -1)
        else:
            self.cv.yview_scroll(passos_roda(ev), "units")
            self._agendar_fila()

    def _mostrar(self, pos):
        """Rola até a posição."""
        if not self.itens or pos >= len(self.itens):
            return
        total = (len(self.itens) + self._cols - 1) // self._cols * self._ch + 20
        y = (pos // self._cols) * self._ch
        self.cv.yview_moveto(max(0.0, (y - 20) / max(1, total)))
        self._agendar_fila()

    def _menu_contexto(self, ev):
        i, _z = self._em(ev)
        if i is None:
            return
        if i not in self.sel:
            self.sel = {i}
            self._redesenhar()
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="🔍 Ampliar", command=lambda: self.ver(i), accelerator="Enter")
        m.add_command(label="🗑 Remover", command=self.remover, accelerator="Delete")
        m.add_separator()
        m.add_command(label="⟳ Girar 90° à direita", command=lambda: self.girar(90), accelerator="R")
        m.add_command(label="⟲ Girar 90° à esquerda", command=lambda: self.girar(-90), accelerator="Shift+R")
        m.add_command(label="↻ Girar 180°", command=lambda: self.girar(180), accelerator="Ctrl+R")
        m.add_command(label="⧉ Multiplicar…", command=self.multiplicar, accelerator="Ctrl+D")
        m.add_separator()
        m.add_command(label="✂ Dividir: cortar / não cortar depois desta", command=self.alternar_corte_sel, accelerator="C")
        m.add_command(label="⬜ Página em branco depois", command=self.em_branco, accelerator="B")
        m.add_command(label="➕ Inserir de outro PDF depois…", command=self.inserir_de_outro, accelerator="I")
        m.add_command(label="🔁 Substituir por páginas de outro PDF…", command=self.substituir)
        m.add_separator()
        m.add_command(label="✎ Editar página (omitir, mover, recortar…)", command=self.editar_pagina, accelerator="E")
        m.add_command(label="✍ Anotar (texto, carimbo, assinatura)…", command=self.anotar, accelerator="N")
        m.add_command(label="🏷 Numerar / carimbar…", command=self.abrir_camadas, accelerator="M")
        m.tk_popup(ev.x_root, ev.y_root)

    # ── ver ampliado ─────────────────────────────────────────────────────────
    def ver(self, pos):
        if not self.itens:
            return
        est = {"i": pos, "z": 1.0, "foto": None}
        win = tk.Toplevel(self.winfo_toplevel())
        win.title("Página ampliada")
        win.geometry(f"{esc(860)}x{esc(900)}")
        try:
            win.state("zoomed")
        except Exception:
            pass
        barra = ttk.Frame(win)
        barra.pack(fill="x", padx=8, pady=6)
        lbl = ttk.Label(barra, text="")
        corpo = ttk.Frame(win)
        corpo.pack(fill="both", expand=True)
        cv = tk.Canvas(corpo, bg=_c("visor", "#4b5563"), highlightthickness=0)
        vsb = ttk.Scrollbar(corpo, orient="vertical", command=cv.yview)
        hsb = ttk.Scrollbar(win, orient="horizontal", command=cv.xview)
        cv.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        hsb.pack(side="bottom", fill="x")
        vsb.pack(side="right", fill="y")
        cv.pack(side="left", fill="both", expand=True)

        def desenhar():
            it = self.itens[est["i"]]
            cv.delete("all")
            if it.get("branca"):
                lbl.config(text=f"Posição {est['i'] + 1} de {len(self.itens)} — página em branco")
                return
            pg = self._doc(it["f"])[it["p"]]
            esc = est["z"] * 80 / 72
            pix = pg.get_pixmap(matrix=fitz.Matrix(esc, esc).prerotate(it["rot"]))
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            est["foto"] = ImageTk.PhotoImage(img)
            cv.create_image(max(0, (cv.winfo_width() - img.width) // 2), 0, image=est["foto"], anchor="nw")
            cv.configure(scrollregion=(0, 0, max(img.width, cv.winfo_width()), img.height))
            lbl.config(text=f"Posição {est['i'] + 1} de {len(self.itens)}  ·  página {it['p'] + 1} de “"
                            f"{os.path.basename(self.fontes[it['f']])}”  ·  zoom {int(est['z'] * 100)}%")

        def ir(d):
            n = est["i"] + d
            if 0 <= n < len(self.itens):
                est["i"] = n
                cv.yview_moveto(0)
                desenhar()

        def zoom(f):
            est["z"] = max(0.3, min(5.0, est["z"] * f))
            desenhar()

        ttk.Button(barra, text="◀", width=3, command=lambda: ir(-1)).pack(side="left")
        ttk.Button(barra, text="▶", width=3, command=lambda: ir(1)).pack(side="left", padx=(2, 10))
        ttk.Button(barra, text="−", width=3, command=lambda: zoom(1 / 1.25)).pack(side="left")
        ttk.Button(barra, text="+", width=3, command=lambda: zoom(1.25)).pack(side="left", padx=(2, 10))
        lbl.pack(side="left")
        for tecla, d in (("<Left>", -1), ("<Right>", 1), ("<Prior>", -1), ("<Next>", 1)):
            win.bind(tecla, lambda e, d=d: ir(d))
        cv.bind("<MouseWheel>", lambda e: (zoom(1.1 if e.delta > 0 else 1 / 1.1) if (e.state & 0x4)
                                           else cv.yview_scroll(passos_roda(e), "units")))
        cv.bind("<Configure>", lambda e: desenhar())
        win.after(60, desenhar)
        win.focus_set()

    # ── partes (cálculo em segundo plano) ────────────────────────────────────
    def _mb_bytes(self):
        try:
            return max(0, int(float(self.var_mb.get()) * 1048576))
        except Exception:
            return 0

    def _agendar_partes(self, rapido=False):
        self._gen += 1
        if self._job_partes:
            try:
                self.after_cancel(self._job_partes)
            except Exception:
                pass
        self._partes_provisorias()
        self._job_partes = self.after(150 if rapido else 700, self._calcular_partes)

    def _nomes_padrao(self, n_partes):
        base = nome_seguro(self.var_base.get()) or "documento"
        if n_partes == 1:
            return [base + "_editado"]
        return [f"{base}_parte{k}" for k in range(1, n_partes + 1)]

    def _partes_provisorias(self):
        """Mostra já os cortes (sem esperar o cálculo de MB/tamanho)."""
        if not self.itens:
            self._partes = []
            self._preencher_lista("")
            return
        grupos = grupos_por_cortes(self.itens)
        nomes = self._nomes_padrao(len(grupos))
        self._partes = [{"nome": nomes[k], "pos": g, "tam": None} for k, g in enumerate(grupos)]
        self._preencher_lista("⏳ calculando…" if (self._mb_bytes() or self.var_calc.get()) else "")

    def _nivel(self):
        return dict(NIVEIS_COMPRESSAO).get(self.var_comp.get())

    def _caminhos_efetivos(self, paths, nivel):
        """Sem compressão: os próprios PDFs. Com compressão: cópias comprimidas (feitas uma vez e reaproveitadas)."""
        if not nivel:
            return list(paths)
        res = []
        for p in paths:
            try:
                chave = (p, os.path.getmtime(p), nivel)
            except OSError:
                res.append(p)
                continue
            with self._comp_lock:
                if chave not in self._comp_cache:
                    destino = os.path.join(self._pasta_tmp, f"c{len(self._comp_cache)}.pdf")
                    try:
                        comprimir_arquivo(p, destino, nivel)
                        self._comp_cache[chave] = destino
                    except Exception:
                        self._comp_cache[chave] = p            # não deu para comprimir: usa o original
                res.append(self._comp_cache[chave])
        return res

    def _calcular_partes(self):
        self._job_partes = None
        if not self.itens:
            return
        gen = self._gen
        self._recalcular_camadas()
        itens = [dict(i) for i in self.itens]
        paths = list(self.fontes)
        mb = self._mb_bytes()
        calc = bool(self.var_calc.get())
        nivel = self._nivel()
        if not mb and not calc:
            return
        threading.Thread(target=self._trabalho_partes, args=(gen, itens, paths, mb, calc, nivel), daemon=True).start()

    def _trabalho_partes(self, gen, itens, paths, mb, calc, nivel=None):
        docs = {}
        try:
            for k, p in enumerate(self._caminhos_efetivos(paths, nivel)):
                docs[k] = fitz.open(p)
            cancelado = lambda: self._gen != gen
            grupos = grupos_por_cortes(itens)
            avisos = []
            if mb:
                novos, cache = [], {}
                for g in grupos:
                    partes, av = partir_por_mb(itens, g, mb, docs, cancelado, cache)
                    novos.extend(partes)
                    avisos.extend(av)
                    if cancelado():
                        return
                grupos = novos
            tams = []
            if calc or mb:
                for g in grupos:
                    if cancelado():
                        return
                    tams.append(tamanho_doc([itens[p] for p in g], docs))
            self._fila_res.put(("partes", gen, grupos, tams, avisos, None))
        except Exception as e:
            self._fila_res.put(("partes", gen, [], [], [], str(e)))
        finally:
            for d in docs.values():
                try:
                    d.close()
                except Exception:
                    pass

    def _poll(self):
        try:
            while True:
                msg = self._fila_res.get_nowait()
                if msg[0] == "partes":
                    _t, gen, grupos, tams, avisos, erro = msg
                    if gen == self._gen:
                        self._aplicar_partes(grupos, tams, avisos, erro)
                elif msg[0] == "salvou":
                    self._fim_salvar(*msg[1:])
        except queue.Empty:
            pass
        if self.winfo_exists():
            self.after(150, self._poll)

    def _aplicar_partes(self, grupos, tams, avisos, erro):
        if erro:
            self._preencher_lista(f"❌ {erro}")
            return
        nomes = self._nomes_padrao(len(grupos))
        self._partes = [{"nome": nomes[k], "pos": g, "tam": (tams[k] if k < len(tams) else None)}
                        for k, g in enumerate(grupos)]
        self._preencher_lista("  ".join("⚠ " + a for a in avisos[:2]))

    def _chave_nome(self, pos):
        return tuple(self.itens[p]["id"] for p in pos if p < len(self.itens))

    def _preencher_lista(self, aviso):
        self.tv.delete(*self.tv.get_children())
        for k, parte in enumerate(self._partes):
            nome = self._nomes.get(self._chave_nome(parte["pos"]), parte["nome"])
            parte["nome"] = nome
            self.tv.insert("", "end", iid=str(k), values=(
                k + 1, rotulo_pos(parte["pos"]), len(parte["pos"]), nome,
                fmt_bytes(parte["tam"]) if parte["tam"] is not None else "—"))
        n = len(self._partes)
        total = sum(p["tam"] for p in self._partes if p["tam"] is not None)
        resumo = f"{n} parte(s)" + (f"  ·  total {fmt_bytes(total)}" if total else "")
        self.lbl_partes.config(text=(resumo + ("   " + aviso if aviso else "")) if self.itens else "")
        self._atualizar_status()

    def _linha_escolhida(self, _e=None):
        linhas = [int(i) for i in self.tv.selection() if i.isdigit() and int(i) < len(self._partes)]
        if not linhas:
            return
        pos = set()
        for i in linhas:
            pos |= set(self._partes[i]["pos"])
        self.sel = pos
        self._redesenhar()
        self._mostrar(min(pos))

    def _editar_nome(self, ev):
        iid = self.tv.identify_row(ev.y)
        if not iid or self.tv.identify_column(ev.x) != "#4":
            return
        self._editar_nome_iid(iid)

    def renomear_parte(self, _e=None):
        """F2: renomeia a parte selecionada na lista (ou a que contém a página selecionada; senão, a 1ª)."""
        if not self._partes:
            return "break"
        iid = None
        linhas = [i for i in self.tv.selection() if i.isdigit() and int(i) < len(self._partes)]
        if linhas:
            iid = linhas[0]
        elif self.sel:
            p0 = min(self.sel)
            for k, parte in enumerate(self._partes):
                if p0 in parte["pos"]:
                    iid = str(k)
                    break
        if iid is None:
            iid = "0"
        self.tv.see(iid)
        self.update_idletasks()
        self._editar_nome_iid(iid)
        return "break"

    @staticmethod
    def _nome_limpo(texto):
        novo = nome_seguro(texto or "")
        if novo.lower().endswith(".pdf"):
            novo = novo[:-4].strip()
        return novo

    def _info_partes(self):
        """[(nome, posições)] das partes conforme os CORTES (é o que a grade e a janela “Nomear partes” mostram)."""
        grupos = grupos_por_cortes(self.itens)
        padrao = self._nomes_padrao(len(grupos))
        return [(self._nomes.get(self._chave_nome(g), padrao[k]), g) for k, g in enumerate(grupos)]

    def _definir_nome(self, pos, texto):
        """Dá nome a UMA parte (com desfazer). Nome vazio = volta ao nome padrão."""
        chave = self._chave_nome(pos)
        novo = self._nome_limpo(texto)
        if (novo or None) == self._nomes.get(chave):
            return
        self._push()
        if novo:
            self._nomes[chave] = novo
        else:
            self._nomes.pop(chave, None)
        self._depois_de_mudar()

    def _renomear_na_grade(self, k):
        """Duplo clique na etiqueta da parte (na grade): campo de texto ali mesmo."""
        pill = next((p for p in self._pills if p[4] == k), None)
        infos = self._info_partes()
        if pill is None or k >= len(infos):
            return
        nome, pos = infos[k]
        x_a, y_a, x_b, y_b, _k = pill
        ent = ttk.Entry(self.cv)
        win = self.cv.create_window(x_a - 28, y_a - 3, window=ent, anchor="nw", width=max(esc(190), x_b - x_a + 28), height=esc(26))
        ent.insert(0, nome)
        ent.focus_set()
        ent.select_range(0, "end")
        feito = {"v": False}

        def fechar(gravar):
            if feito["v"]:
                return
            feito["v"] = True
            texto = ent.get() if gravar else None
            try:
                self.cv.delete(win)
                ent.destroy()
            except tk.TclError:
                pass
            if texto is not None:
                self._definir_nome(pos, texto)
        ent.bind("<Return>", lambda e: fechar(True))
        ent.bind("<FocusOut>", lambda e: fechar(True))
        ent.bind("<Escape>", lambda e: fechar(False))

    def _aplicar_nomes(self, novos):
        """`novos`: {tupla_de_ids: nome} — vários nomes de uma vez, como UM passo de desfazer."""
        self._push()
        for chave, nome in novos.items():
            if nome:
                self._nomes[chave] = nome
            else:
                self._nomes.pop(chave, None)
        self._depois_de_mudar()

    def nomear_partes(self):
        """Janela para dar nome a todas as partes de uma vez: tabela editável, padrão com {n} {arquivo}…,
        1ª linha de texto de cada parte, marcadores e lista colada."""
        if not self.itens:
            messagebox.showinfo("Nomear partes", "Abra um PDF primeiro.", parent=self.winfo_toplevel())
            return
        JanelaNomearPartes(self)

    def _editar_nome_iid(self, iid):
        caixa = self.tv.bbox(iid, "#4")
        if not caixa:
            return
        x, y, w, h = caixa
        parte = self._partes[int(iid)]
        ent = ttk.Entry(self.tv)
        ent.place(x=x, y=y, width=w, height=h)
        ent.insert(0, parte["nome"])
        ent.focus_set()
        ent.select_range(0, "end")

        feito = {"v": False}

        def fechar(gravar):
            if feito["v"]:
                return
            feito["v"] = True
            texto = ent.get() if gravar else None
            ent.destroy()
            if texto is not None:
                self._definir_nome(parte["pos"], texto)

        ent.bind("<Return>", lambda e: fechar(True))
        ent.bind("<FocusOut>", lambda e: fechar(True))
        ent.bind("<Escape>", lambda e: fechar(False))

    def _carregar_base_re(self, caminho):
        """{RE sem zeros à esquerda: nome} lido de .xlsx/.xls/.csv (colunas achadas pelo cabeçalho: RE/REGISTRO/MATRICULA e NOME)."""
        if caminho in self._base_re:
            return self._base_re[caminho]
        if _cadastro is not None:                # o cadastro conhece as colunas que a pessoa escolheu em ⚙ Formato do cadastro
            base = {k.lstrip("0"): v for k, v in _cadastro.carregar_re_nome(caminho).items() if k.lstrip("0")}
            self._base_re[caminho] = base
            return base
        import csv
        def norm(t):
            t = unicodedata.normalize("NFD", str(t))
            return re.sub(r"[^A-Z0-9 ]", " ", "".join(c for c in t if unicodedata.category(c) != "Mn").upper()).strip()
        if caminho.lower().endswith((".csv", ".txt")):
            for enc in ("utf-8-sig", "cp1252"):
                try:
                    with open(caminho, encoding=enc, newline="") as fh:
                        amostra = fh.read(4096); fh.seek(0)
                        try: dial = csv.Sniffer().sniff(amostra, delimiters=";,\t|")
                        except csv.Error: dial = csv.excel
                        linhas = list(csv.reader(fh, dial))
                    break
                except UnicodeDecodeError:
                    linhas = []
        else:
            try:
                import openpyxl
                wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
                linhas = [list(r) for r in wb.active.iter_rows(values_only=True)]
                wb.close()
            except Exception:
                import pandas as pd
                df = pd.read_excel(caminho, header=None, dtype=str)
                linhas = df.values.tolist()
        if not linhas:
            raise ValueError("A planilha está vazia.")
        cab = [norm(c) if c is not None else "" for c in linhas[0]]
        c_nome = next((i for i, c in enumerate(cab) if "NOME" in c), None)
        if c_nome is None:
            c_nome = next((i for i, c in enumerate(cab) if "COLABORADOR" in c or "FUNCIONARIO" in c), None)
        c_re = next((i for i, c in enumerate(cab) if i != c_nome and any(p in c.split() for p in ("RE", "REGISTRO", "MATRICULA"))), None)
        if c_re is None:                         # ex.: planilha «Consulta de Cadastro»: coluna "Funcionário" = RE
            c_re = next((i for i, c in enumerate(cab) if i != c_nome and c in ("FUNCIONARIO", "CODIGO", "COD", "CODIGO FUNCIONARIO", "COD FUNCIONARIO")), None)
        if c_re is None or c_nome is None:
            raise ValueError("Não achei as colunas de código e NOME no cabeçalho da planilha.")
        base = {}
        for l in linhas[1:]:
            if len(l) <= max(c_re, c_nome) or l[c_re] is None or l[c_nome] is None:
                continue
            r = str(l[c_re]).strip()
            r = r[:-2] if r.endswith(".0") else r
            n = re.sub(r"\s+", " ", str(l[c_nome])).strip()
            if r.lstrip("0") and n and n.lower() != "nan":
                base[r.lstrip("0")] = n
        self._base_re[caminho] = base
        return base

    def nomear_por_lista(self):
        """Janela com um campo de texto: uma linha por parte, na ordem da lista. Linha em branco = mantém o nome."""
        if not self._partes:
            messagebox.showinfo("Lista de nomes", "Abra um PDF primeiro — ainda não há partes para nomear.",
                                parent=self.winfo_toplevel())
            return
        partes = list(self._partes)
        win = tk.Toplevel(self.winfo_toplevel())
        win.title("Lista de nomes das partes")
        win.transient(self.winfo_toplevel())
        ttk.Label(win, text=f"Nomes das partes — um por linha, na ordem da lista ({len(partes)} parte(s)):",
                  font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=12, pady=(12, 2))
        ttk.Label(win, text="Cole uma lista (ex.: nomes ou “CÓDIGO - NOME”). Linha em branco mantém o nome atual; "
                            "sem “.pdf”.", style="Suave.TLabel").pack(anchor="w", padx=12)
        fr = ttk.Frame(win)
        fr.pack(fill="both", expand=True, padx=12, pady=6)
        txt = tk.Text(fr, width=60, height=min(18, max(6, len(partes) + 1)), font=("Consolas", 10), undo=True, wrap="none")
        sb = ttk.Scrollbar(fr, command=txt.yview)
        txt.config(yscrollcommand=sb.set)
        txt.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        txt.insert("1.0", "\n".join(p["nome"] for p in partes))
        txt.focus_set()
        lbl = ttk.Label(win, text="", style="Suave.TLabel")
        lbl.pack(anchor="w", padx=12)

        # linha só com número = RE → vira o NOME da pessoa, pela planilha
        fp = ttk.LabelFrame(win, text=" Código na lista → nome (pelo cadastro) ")
        fp.pack(fill="x", padx=12, pady=(6, 0))
        var_trocar = tk.BooleanVar(value=True)
        var_com_re = tk.BooleanVar(value=False)
        ttk.Checkbutton(fp, text="Linha só com o código vira o nome da pessoa", variable=var_trocar).grid(
            row=0, column=0, columnspan=3, sticky="w", padx=6, pady=(4, 0))
        ttk.Checkbutton(fp, text="Manter o código na frente (CÓDIGO - NOME)", variable=var_com_re).grid(
            row=1, column=0, columnspan=3, sticky="w", padx=6)
        ttk.Label(fp, text="Cadastro:").grid(row=2, column=0, sticky="w", padx=6, pady=4)
        ttk.Entry(fp, textvariable=self.var_planilha, width=48).grid(row=2, column=1, sticky="we", pady=4)

        def escolher_pl():
            c = filedialog.askopenfilename(parent=win, title="Cadastro (planilha de pessoas)",
                                           filetypes=[("Planilhas", "*.xlsx *.xls *.csv"), ("Todos", "*.*")])
            if c:
                self.var_planilha.set(c)
        ttk.Button(fp, text="…", width=3, command=escolher_pl).grid(row=2, column=2, padx=6)

        def formato():
            try:
                from cadastro_ui import dialogo_cadastro
            except Exception:
                messagebox.showinfo("Cadastro", "A janela de formato do cadastro não está disponível nesta instalação.", parent=win)
                return
            self._base_re.clear()
            dialogo_cadastro(win, self.var_planilha)
        ttk.Button(fp, text="⚙ Formato do cadastro…", command=formato).grid(row=3, column=1, sticky="w", padx=0, pady=(0, 6))
        fp.columnconfigure(1, weight=1)

        def contar(_e=None):
            n = len([l for l in txt.get("1.0", "end").splitlines() if l.strip()])
            lbl.config(text=f"{n} nome(s) digitado(s) · {len(partes)} parte(s)" + ("" if n == len(partes) else "  ⚠ quantidades diferentes"))
        txt.bind("<KeyRelease>", contar)
        contar()

        def aplicar():
            linhas = txt.get("1.0", "end").splitlines()
            nao_achou = []
            if var_trocar.get() and any(re.fullmatch(r"\s*\d+\s*", l) for l in linhas):
                pl = self.var_planilha.get().strip()
                try:
                    if not pl or not os.path.isfile(pl):
                        raise ValueError("Escolha o cadastro (código e nome) para trocar os códigos pelos nomes.")
                    base = self._carregar_base_re(pl)
                except Exception as e:
                    messagebox.showwarning("Lista de nomes", str(e), parent=win)
                    return
                for i, l in enumerate(linhas):
                    if re.fullmatch(r"\s*\d+\s*", l):
                        r = l.strip()
                        n = base.get(r.lstrip("0"))
                        if n:
                            linhas[i] = f"{r} - {n}" if var_com_re.get() else n
                        else:
                            nao_achou.append(r)
                            linhas[i] = ""              # RE que não está na planilha: mantém o nome atual da parte
            novos = {}
            for k, parte in enumerate(partes):
                if k >= len(linhas):
                    break
                novo = self._nome_limpo(linhas[k])
                if not novo or novo == parte["nome"]:
                    continue
                novos[self._chave_nome(parte["pos"])] = novo
            extra = len([l for l in linhas[len(partes):] if l.strip()])
            win.destroy()
            if novos:
                self._aplicar_nomes(novos)
            avisos = []
            if nao_achou:
                avisos.append("Código(s) que NÃO estão no cadastro (mantive o nome atual da parte): " + ", ".join(nao_achou))
            if extra:
                avisos.append(f"{extra} nome(s) a mais ficaram sem parte (a lista tem só {len(partes)} parte(s)).")
            if avisos:
                messagebox.showwarning("Lista de nomes", "\n\n".join(avisos), parent=self.winfo_toplevel())
        bt = ttk.Frame(win)
        bt.pack(fill="x", padx=12, pady=(2, 12))
        ttk.Button(bt, text="✔ Aplicar nomes", command=aplicar).pack(side="right")
        ttk.Button(bt, text="Cancelar", command=win.destroy).pack(side="right", padx=6)
        win.bind("<Escape>", lambda e: win.destroy())
        win.update_idletasks()
        top = self.winfo_toplevel()
        win.geometry("+%d+%d" % (top.winfo_rootx() + 60, top.winfo_rooty() + 60))
        win.grab_set()

    # ── mover / juntar partes pela lista ──────────────────────────────────────
    def _partes_prontas(self):
        """A lista precisa estar calculada (com o limite de MB, os tamanhos chegam depois)."""
        if self._mb_bytes() and (self._job_partes or any(p["tam"] is None for p in self._partes)):
            messagebox.showinfo("Partes", "Aguarde o cálculo da lista terminar (a coluna Tamanho é preenchida) e tente de novo.",
                                parent=self.winfo_toplevel())
            return False
        return bool(self._partes)

    def _materializar_cortes(self):
        """Transforma as partes mostradas (inclusive as do limite de MB) em cortes fixos."""
        n = len(self.itens)
        for it in self.itens:
            it["corte"] = False
        for parte in self._partes:
            ultimo = parte["pos"][-1]
            if ultimo < n - 1:
                self.itens[ultimo]["corte"] = True

    def _aplicar_grupos(self, grupos, selecionar):
        """Refaz a ordem das páginas conforme `grupos` (listas de posições) e marca os cortes entre eles.
        `selecionar` = índices (na nova lista de partes) a deixar selecionados."""
        novos = []
        for gi, g in enumerate(grupos):
            for k, p in enumerate(g):
                it = self.itens[p]
                it["corte"] = (k == len(g) - 1 and gi < len(grupos) - 1)
                novos.append(it)
        self.itens = novos
        self.sel = set()
        self._depois_de_mudar()                      # redesenha e atualiza a lista (provisória)
        for i in selecionar:
            if str(i) in self.tv.get_children():
                self.tv.selection_add(str(i))
        if selecionar and str(selecionar[0]) in self.tv.get_children():
            self.tv.see(str(selecionar[0]))

    def mover_partes(self, linhas, destino):
        """Move as partes `linhas` (índices da lista) para ANTES da parte número `destino` (len = no fim)."""
        if not self._partes_prontas() or not linhas:
            return
        linhas = sorted(set(linhas))
        n = len(self._partes)
        destino = max(0, min(destino, n))
        if linhas == list(range(linhas[0], linhas[-1] + 1)) and linhas[0] <= destino <= linhas[-1] + 1:
            return                                    # soltou no mesmo lugar
        self._push()
        self._materializar_cortes()
        grupos = [list(p["pos"]) for p in self._partes]
        mover = [grupos[i] for i in linhas]
        resto = [g for i, g in enumerate(grupos) if i not in set(linhas)]
        ponto = destino - sum(1 for i in linhas if i < destino)
        self._aplicar_grupos(resto[:ponto] + mover + resto[ponto:], list(range(ponto, ponto + len(mover))))

    def _linhas_selecionadas(self):
        return sorted(int(i) for i in self.tv.selection() if i.isdigit() and int(i) < len(self._partes))

    def subir_partes(self):
        linhas = self._linhas_selecionadas()
        if linhas and linhas[0] > 0:
            self.mover_partes(linhas, linhas[0] - 1)

    def descer_partes(self):
        linhas = self._linhas_selecionadas()
        if linhas and linhas[-1] < len(self._partes) - 1:
            self.mover_partes(linhas, linhas[-1] + 2)

    def juntar_partes(self):
        linhas = self._linhas_selecionadas()
        if len(linhas) < 2:
            messagebox.showinfo("Juntar partes", "Selecione duas ou mais partes na lista (Ctrl ou Shift) para juntá-las.",
                                parent=self.winfo_toplevel())
            return
        if not self._partes_prontas():
            return
        self._push()
        self._materializar_cortes()
        grupos = [list(p["pos"]) for p in self._partes]
        junto = [p for i in linhas for p in grupos[i]]
        antes = linhas[0]
        resto = [g for i, g in enumerate(grupos) if i not in set(linhas)]
        self._aplicar_grupos(resto[:antes] + [junto] + resto[antes:], [antes])

    # arrastar linhas da lista
    def _tv_apertou(self, ev):
        self._tv_arr = None
        row = self.tv.identify_row(ev.y)
        if not row or self.tv.identify_region(ev.x, ev.y) != "cell":
            return None
        mod = bool(ev.state & 0x5)
        sel = set(self.tv.selection())
        if row in sel and len(sel) > 1 and not mod:
            self._tv_arr = {"linhas": sorted(int(i) for i in sel), "x": ev.x, "y": ev.y, "mov": False, "alvo": None, "unico": row}
            return "break"                             # mantém a seleção múltipla para poder arrastar o grupo
        self._tv_arr = {"linhas": [int(row)], "x": ev.x, "y": ev.y, "mov": False, "alvo": None, "unico": None}
        return None

    def _tv_moveu(self, ev):
        a = self._tv_arr
        if not a:
            return
        if not a["mov"] and abs(ev.x - a["x"]) + abs(ev.y - a["y"]) > 8:
            a["mov"] = True
            self.tv.config(cursor="fleur")
        if not a["mov"]:
            return
        for iid in self.tv.get_children():
            self.tv.item(iid, tags=())
        row = self.tv.identify_row(ev.y)
        if row:
            x, y, w, h = self.tv.bbox(row)
            a["alvo"] = int(row) + (1 if ev.y > y + h / 2 else 0)
            self.tv.item(row, tags=("alvo",))
        else:
            a["alvo"] = len(self._partes) if ev.y > 0 else None

    def _tv_soltou(self, ev):
        a, self._tv_arr = self._tv_arr, None
        self.tv.config(cursor="")
        for iid in self.tv.get_children():
            self.tv.item(iid, tags=())
        if not a:
            return
        if a["mov"] and a["alvo"] is not None:
            self.mover_partes(a["linhas"], a["alvo"])
        elif a["unico"]:
            self.tv.selection_set(a["unico"])

    # ── salvar só a seleção ──
    def salvar_selecao(self):
        if not self.itens or not self.sel:
            messagebox.showinfo("Salvar a seleção", "Selecione primeiro as páginas (ou partes) que quer salvar.",
                                parent=self.winfo_toplevel())
            return
        if self._ocupado:
            return
        pos = sorted(self.sel)
        n_blocos = 1
        for k in range(1, len(pos)):
            if pos[k] != pos[k - 1] + 1 or self.itens[pos[k - 1]].get("corte"):
                n_blocos += 1
        win = tk.Toplevel(self.winfo_toplevel())
        win.title("Salvar só a seleção")
        win.transient(self.winfo_toplevel())
        win.resizable(False, False)
        modo = tk.StringVar(value="juntas")
        base = tk.StringVar(value=(nome_seguro(self.var_base.get()) or "documento") + "_selecao")
        ttk.Label(win, text=f"{len(pos)} página(s) selecionada(s) em {n_blocos} bloco(s) contínuo(s).  Como salvar?",
                  font=(FONTE, 10, "bold")).pack(anchor="w", padx=14, pady=(12, 6))
        ttk.Radiobutton(win, text="Juntas num único PDF, na ordem em que aparecem na mesa", value="juntas", variable=modo).pack(
            anchor="w", padx=22, pady=2)
        ttk.Radiobutton(win, text=f"Separadas: um PDF para cada bloco contínuo  ({n_blocos} arquivo(s))", value="blocos",
                        variable=modo).pack(anchor="w", padx=22, pady=2)
        ttk.Radiobutton(win, text=f"Separadas: um PDF para cada página  ({len(pos)} arquivo(s))", value="paginas",
                        variable=modo).pack(anchor="w", padx=22, pady=2)
        f = ttk.Frame(win)
        f.pack(fill="x", padx=14, pady=(10, 2))
        ttk.Label(f, text="Nome base:").pack(side="left")
        ttk.Entry(f, textvariable=base, width=40).pack(side="left", padx=6, fill="x", expand=True)
        ttk.Label(win, text="A compressão e o limite de MB do painel valem aqui também.", style="Suave.TLabel").pack(
            anchor="w", padx=14, pady=(2, 6))
        rod = ttk.Frame(win)
        rod.pack(fill="x", padx=14, pady=(4, 12))

        def ok():
            m = modo.get()
            if m == "juntas":
                grupos = [pos]
            elif m == "blocos":
                grupos, atual = [], [pos[0]]
                for k in range(1, len(pos)):
                    if pos[k] != pos[k - 1] + 1 or self.itens[pos[k - 1]].get("corte"):
                        grupos.append(atual)
                        atual = []
                    atual.append(pos[k])
                grupos.append(atual)
            else:
                grupos = [[p] for p in pos]
            nome = nome_seguro(base.get()) or "selecao"
            partes = [(nome if len(grupos) == 1 else f"{nome}_{k}", g) for k, g in enumerate(grupos, 1)]
            win.destroy()
            self._salvar_grupos(partes)

        b_ok = ttk.Button(rod, text="Salvar", command=ok)
        try:
            b_ok.configure(style="Accent.TButton")
        except Exception:
            pass
        b_ok.pack(side="right")
        ttk.Button(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=6)
        win.grab_set()

    # ── camadas automáticas: numerar / Bates / carimbo / timbre (com prévia nas miniaturas) ──
    def _recalcular_camadas(self):
        resolver_camadas(self.itens, self.camadas, self.fontes)

    def _camadas_mudaram(self):
        """Chamado quando a pessoa mexe numa camada: refaz as miniaturas (com um pequeno atraso para não travar)."""
        self.modificado = True
        if getattr(self, "_cam_snap", None) is not None:            # 1ª mudança desta sessão da janela: vira UM passo do histórico
            self._desfazer.append(self._cam_snap)
            del self._desfazer[:-100]
            self._refazer.clear()
            self._cam_snap = None
            self._atualizar_desfazer_ui()
        if getattr(self, "_job_cam", None):
            try:
                self.after_cancel(self._job_cam)
            except Exception:
                pass

        def refazer():
            self._job_cam = None
            self._cache.clear()
            self._gen += 1
            self._recalcular_camadas()
            self._depois_de_mudar()
        self._job_cam = self.after(250, refazer)

    def abrir_camadas(self):
        topo = self.winfo_toplevel()
        if _extras is None:
            messagebox.showinfo("Numerar / carimbar", "Recurso indisponível nesta versão.", parent=topo)
            return
        if not self.itens:
            messagebox.showinfo("Numerar / carimbar", "Abra um PDF primeiro.", parent=topo)
            return
        jan = getattr(self, "_jan_camadas", None)
        if jan is not None and jan.winfo_exists():
            jan.lift()
            return
        self._cam_snap = self._snap("Numerar / carimbar")
        self._jan_camadas = JanelaCamadas(self)

    # ── higienizar ao salvar ─────────────────────────────────────────────────
    def _opts_hig(self):
        """Opções de higienização se estiver ligado (None = desligado). Chamar só na thread da tela."""
        if _extras is None or not self.var_hig.get():
            return None
        return dict(self.hig_opcoes)

    def _opcoes_higienizar(self):
        topo = self.winfo_toplevel()
        if _extras is None:
            messagebox.showinfo("Higienizar", "Recurso indisponível nesta versão.", parent=topo)
            return
        win = tk.Toplevel(topo)
        win.title("Higienizar ao salvar")
        win.transient(topo)
        ttk.Label(win, text="O que remover do PDF ao salvar (ou enviar para outra ferramenta):",
                  wraplength=esc(420), justify="left").pack(anchor="w", padx=14, pady=(12, 6))
        vs = {k: tk.BooleanVar(value=self.hig_opcoes.get(k, False)) for k in OPCOES_HIGIENIZAR_PADRAO}
        for k, v in vs.items():
            ttk.Checkbutton(win, text=ROTULOS_HIGIENIZAR[k], variable=v).pack(anchor="w", padx=20, pady=1)
        ttk.Label(win, text="O texto e as imagens das páginas (inclusive a camada de OCR) não são alterados.",
                  style="Suave.TLabel", wraplength=esc(420), justify="left").pack(anchor="w", padx=14, pady=(8, 2))

        def ok():
            self.hig_opcoes = {k: bool(v.get()) for k, v in vs.items()}
            if any(self.hig_opcoes.values()):
                self.var_hig.set(True)
            win.destroy()
        rod = ttk.Frame(win)
        rod.pack(fill="x", padx=14, pady=10)
        b = ttk.Button(rod, text="OK", command=ok)
        try:
            b.configure(style="Accent.TButton")
        except Exception:
            pass
        b.pack(side="right")
        ttk.Button(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=6)
        win.grab_set()

    def _higienizar_doc(self, d, opts, nome=""):
        """Limpa o documento montado (thread de salvar). Guarda um resumo do que havia para o registro."""
        if not opts:
            return
        antes = _extras.higienizar_doc(d, **opts)
        linhas = _extras.resumo_inspecao(antes)
        self._hig_log.append(f"🧹 {nome}: removido → " + ("; ".join(linhas) if linhas else "nada a remover"))

    # ── enviar o que está na mesa para outra ferramenta ──────────────────────
    destinos_envio = None          # o programa que hospeda a mesa define: função(caminhos, pasta_saida[, chave]) que entrega

    def enviar_para_ferramenta(self, chave=None):
        """Grava (em temporários) o resultado atual da mesa, com todas as edições, e entrega a outra ferramenta.
        Com `chave` (ferramenta do menu lateral), entrega direto a ela, sem perguntar."""
        topo = self.winfo_toplevel()
        if self.destinos_envio is None:
            messagebox.showinfo("Enviar para…", "Este recurso funciona dentro do Central PDF.", parent=topo)
            return
        if not self.itens:
            messagebox.showinfo("Enviar para…", "Abra um PDF primeiro.", parent=topo)
            return
        if self._ocupado:
            return
        if self._mb_bytes() and (self._job_partes or any(p["tam"] is None for p in self._partes)):
            tentativas = getattr(self, "_espera_envio", 0)
            if tentativas < 200:                                     # espera o cálculo das partes terminar e continua sozinho
                self._espera_envio = tentativas + 1
                self.lbl_status.config(text="↗ calculando as partes… (o envio continua sozinho)")
                self.after(300, lambda: self.enviar_para_ferramenta(chave))
                return
        self._espera_envio = 0
        self._recalcular_camadas()
        itens = [dict(i) for i in self.itens]
        partes = [(p["nome"], list(p["pos"])) for p in self._partes]
        paths = list(self.fontes)
        pasta_saida = self._pasta_saida() or os.path.expanduser("~")
        destino = tempfile.mkdtemp(prefix="envio_", dir=self._pasta_tmp)
        res = {"gerados": None, "erro": None}
        hig = self._opts_hig()
        self._ocupado = True
        self.btn_salvar.config(state="disabled")
        self.lbl_status.config(text="↗ preparando o que está na mesa…")

        def trabalho():
            docs = {}
            self._hig_log = []
            try:
                for k, p in enumerate(self._caminhos_efetivos(paths, None)):
                    docs[k] = fitz.open(p)
                gerados = []
                for nome, pos in partes:
                    cand, n = os.path.join(destino, (nome_seguro(nome) or "parte") + ".pdf"), 2
                    while os.path.exists(cand):
                        cand = os.path.join(destino, f"{nome_seguro(nome) or 'parte'} ({n}).pdf")
                        n += 1
                    d = montar_doc([itens[q] for q in pos], docs)
                    try:
                        self._higienizar_doc(d, hig, os.path.basename(cand))
                        d.save(cand, garbage=3, deflate=True)
                    finally:
                        d.close()
                    gerados.append(cand)
                res["gerados"] = gerados
            except Exception as e:
                res["erro"] = str(e)
            finally:
                for d in docs.values():
                    try:
                        d.close()
                    except Exception:
                        pass

        threading.Thread(target=trabalho, daemon=True).start()

        def aguardar():
            if res["gerados"] is None and res["erro"] is None:
                self.after(150, aguardar)
                return
            self._ocupado = False
            self.btn_salvar.config(state="normal")
            self._atualizar_status()
            if res["erro"]:
                messagebox.showerror("Enviar para…", f"Não consegui preparar o arquivo:\n{res['erro']}", parent=topo)
                return
            try:
                if chave:
                    self.destinos_envio(res["gerados"], pasta_saida, chave)
                else:
                    self.destinos_envio(res["gerados"], pasta_saida)
            except Exception as e:
                messagebox.showerror("Enviar para…", f"Não consegui entregar à ferramenta:\n{e}", parent=topo)
        self.after(150, aguardar)

    def _salvar_grupos(self, partes):
        pasta = self._pasta_saida()
        try:
            os.makedirs(pasta, exist_ok=True)
        except Exception as e:
            messagebox.showerror("Salvar", f"Pasta de saída inválida:\n{e}", parent=self.winfo_toplevel())
            return
        self._sobre = None                                   # a seleção é sempre salva como cópia
        self._recalcular_camadas()
        itens = [dict(i) for i in self.itens]
        self._ocupado = True
        self.btn_salvar.config(state="disabled")
        self.lbl_status.config(text="💾 salvando a seleção…")
        threading.Thread(target=self._trabalho_salvar, args=(itens, partes, list(self.fontes), pasta, self._nivel(), self._mb_bytes(),
                                                           self._opts_hig()), daemon=True).start()

    # ── salvar ───────────────────────────────────────────────────────────────
    def _mostrar_mais(self, estado=None):
        """Mostra/esconde as opções menos usadas do quadro Salvar (backup do original, higienizar)."""
        aberto = self.f_mais.winfo_manager() != ""
        novo = (not aberto) if estado is None else bool(estado)
        if novo:
            self.f_mais.grid()
        else:
            self.f_mais.grid_remove()
        extras = [x for x, ligado in (("por cima do original", self.var_modo_salvar.get() == "cima"),
                                      ("higienizar ligado", self.var_hig.get())) if ligado]
        self.btn_mais.config(text="▾ Mais opções" if novo else "▸ Mais opções" + (f"  ({', '.join(extras)})" if extras else ""))

    def _atualizar_modo_salvar(self):
        cima = self.var_modo_salvar.get() == "cima"
        if cima:
            self._mostrar_mais(True)                           # por cima do original: o backup precisa estar à vista
        try:
            self.btn_salvar.config(text="💾 Salvar por cima do original" if cima else "💾 Salvar partes")
            self.chk_backup.state(["!disabled"] if cima else ["disabled"])
            self.lbl_aviso_salvar.config(text=(
                "Troca o PDF original pelo resultado da mesa (precisa ser 1 arquivo só: sem cortes). Pede confirmação."
                if cima else "Saída vazia = pasta do original · como cópia, o original NÃO é alterado e nada é sobrescrito"))
        except Exception:
            pass

    def _preparar_sobre(self):
        """Valida o 'salvar por cima'. Devolve o dicionário da operação, ou None (já avisou o motivo)."""
        topo = self.winfo_toplevel()
        orig = self.arquivo
        if not orig or not os.path.isfile(orig):
            messagebox.showinfo("Salvar por cima", "Não achei o arquivo original no disco. Use “Salvar como cópia”.", parent=topo)
            return None
        if eh_imagem(orig):
            messagebox.showinfo("Salvar por cima", "O arquivo aberto é uma IMAGEM — ela não vira PDF “por cima”.\n"
                                "Use “Salvar como cópia”: o PDF é gerado ao lado da imagem.", parent=topo)
            return None
        if len(self._partes) != 1:
            messagebox.showinfo("Salvar por cima",
                                f"A mesa está dividida em {len(self._partes)} partes (cortes ou limite de MB).\n\n"
                                "Salvar por cima só vale para UM arquivo: tire os cortes (e o limite de MB) ou use “Salvar como cópia”.",
                                parent=topo)
            return None
        n_ant = 0
        try:
            with fitz.open(orig) as d0:
                n_ant = len(d0)
        except Exception:
            pass
        backup = ""
        if self.var_backup_orig.get():
            base = os.path.splitext(orig)[0] + "_ORIGINAL"
            backup, n = base + ".pdf", 2
            while os.path.exists(backup):
                backup = f"{base} ({n}).pdf"
                n += 1
        # o nome da parte foi editado na lista (F2 / 2 cliques)? Então o arquivo também é RENOMEADO ao salvar por cima
        novo = ""
        try:
            parte = self._partes[0]
            if self._chave_nome(parte["pos"]) in self._nomes:
                nome_novo = nome_seguro(parte["nome"])
                if nome_novo.lower().endswith(".pdf"):
                    nome_novo = nome_novo[:-4].strip()
                alvo = os.path.join(os.path.dirname(orig), nome_novo + ".pdf") if nome_novo else ""
                if alvo and os.path.normcase(alvo) != os.path.normcase(orig):
                    base_n, n = os.path.splitext(alvo)[0], 2
                    while os.path.exists(alvo):                    # nunca sobrescreve outro arquivo
                        alvo = f"{base_n} ({n}).pdf"
                        n += 1
                    novo = alvo
        except Exception:
            novo = ""
        msg = (f"Vai SUBSTITUIR o arquivo:\n{orig}\n\n{n_ant} página(s) → {len(self.itens)} página(s).\n\n"
               + (f"O arquivo também será RENOMEADO para:\n{os.path.basename(novo)}\n\n" if novo else "")
               + (f"O original será guardado como:\n{os.path.basename(backup)}\n\n" if backup else
                  "ATENÇÃO: sem backup, o original NÃO poderá ser recuperado.\n\n") + "Continuar?")
        if not messagebox.askyesno("Salvar por cima do original", msg, icon="warning", default="no", parent=topo):
            return None
        return {"orig": orig, "backup": backup, "novo": novo, "tmp": os.path.join(os.path.dirname(orig), f".__novo_{os.getpid()}.pdf")}

    def _concluir_sobre(self, tmp, erro):
        """Troca o original pelo arquivo novo (na tela principal: a mesa fecha o PDF antes, o Windows exige)."""
        s, self._sobre = self._sobre, None
        topo = self.winfo_toplevel()
        orig, backup = s["orig"], s["backup"]
        if erro or not os.path.isfile(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
            messagebox.showerror("Salvar por cima", f"Não salvei — o original continua como estava.\n\n{erro or 'arquivo novo não foi criado'}", parent=topo)
            return False
        self._fechar_docs()
        try:
            if backup:
                os.replace(orig, backup)
                try:
                    os.replace(tmp, orig)
                except Exception:
                    os.replace(backup, orig)                      # desfaz: o original volta ao lugar
                    raise
            else:
                os.replace(tmp, orig)
        except Exception as e:
            try:
                os.remove(tmp)
            except OSError:
                pass
            messagebox.showerror("Salvar por cima",
                                 f"Não consegui substituir o arquivo (ele está aberto em outro programa?).\n\n{e}\n\n"
                                 "O original continua como estava.", parent=topo)
            return False
        final, aviso_ren = orig, ""
        novo = s.get("novo") or ""
        if novo:
            try:
                os.replace(orig, novo)                              # o arquivo salvo ganha o nome que você deu na lista
                final = novo
            except Exception as e:
                aviso_ren = f"\n\n⚠ O conteúdo foi salvo, mas não consegui renomear o arquivo para “{os.path.basename(novo)}”: {e}"
        self._ultimo_salvamento = {"tipo": "cima", "orig": orig, "backup": backup, "gerados": [],
                                   "renomeado_para": final if final != orig else ""}
        self.abrir(final)                                          # recarrega a mesa com o arquivo já salvo
        self._atualizar_btn_desf_salvar()
        msg = ("✔ Original substituído" + (f" e renomeado para “{os.path.basename(final)}”" if final != orig else "")
               + (f" (backup: {os.path.basename(backup)})" if backup else "") + "." + aviso_ren)
        messagebox.showinfo("Salvar por cima", msg, parent=topo)
        return True

    def _atualizar_btn_desf_salvar(self):
        try:
            self.btn_desf_salvar.config(state="normal" if self._ultimo_salvamento else "disabled")
        except Exception:
            pass

    def desfazer_salvamento(self):
        """Desfaz o último “Salvar” desta mesa: apaga os arquivos criados ou devolve o original (se havia backup)."""
        s = self._ultimo_salvamento
        topo = self.winfo_toplevel()
        if not s:
            messagebox.showinfo("Desfazer salvamento", "Ainda não há nada salvo para desfazer.", parent=topo)
            return
        if self._ocupado:
            return
        if s["tipo"] == "cima":
            orig, backup = s["orig"], s["backup"]
            if not backup or not os.path.isfile(backup):
                messagebox.showinfo("Desfazer salvamento", "Esse salvamento foi “por cima” e o backup do original não existe mais "
                                    "(ou nem foi guardado): não dá para devolver o original.", parent=topo)
                return
            if not messagebox.askyesno("Desfazer salvamento", f"Devolver o original?\n\n{os.path.basename(orig)} volta a ser o arquivo de antes "
                                       f"(o salvo por cima será trocado pelo backup {os.path.basename(backup)}).\n\nContinuar?", parent=topo):
                return
            self._fechar_docs()
            try:
                os.replace(backup, orig)
                ren = s.get("renomeado_para") or ""
                if ren and os.path.isfile(ren) and os.path.normcase(ren) != os.path.normcase(orig):
                    os.remove(ren)                                  # o arquivo com o nome novo (conteúdo salvo) sai; o original volta ao nome antigo
            except Exception as e:
                messagebox.showerror("Desfazer salvamento", f"Não consegui devolver o original (ele está aberto em outro programa?).\n\n{e}", parent=topo)
                self.abrir(orig)
                return
            self._ultimo_salvamento = None
            self._atualizar_btn_desf_salvar()
            self.abrir(orig)
            messagebox.showinfo("Desfazer salvamento", "✔ O original voltou ao que era antes do salvamento.", parent=topo)
            return
        existentes = [g for g in s["gerados"] if os.path.isfile(g)]
        if not existentes:
            self._ultimo_salvamento = None
            self._atualizar_btn_desf_salvar()
            messagebox.showinfo("Desfazer salvamento", "Os arquivos desse salvamento já não existem.", parent=topo)
            return
        lista = "\n".join("• " + os.path.basename(g) for g in existentes[:10]) + (f"\n… (+{len(existentes) - 10})" if len(existentes) > 10 else "")
        if not messagebox.askyesno("Desfazer salvamento", f"Apagar o(s) {len(existentes)} arquivo(s) que o último salvamento criou?\n\n{lista}", parent=topo):
            return
        falhas = []
        for g in existentes:
            try:
                os.remove(g)
            except OSError as e:
                falhas.append(f"{os.path.basename(g)}: {e}")
        self._ultimo_salvamento = None
        self._atualizar_btn_desf_salvar()
        if falhas:
            messagebox.showwarning("Desfazer salvamento", "Alguns arquivos não puderam ser apagados (estão abertos?):\n\n" + "\n".join(falhas), parent=topo)
        else:
            messagebox.showinfo("Desfazer salvamento", f"✔ {len(existentes)} arquivo(s) apagado(s).", parent=topo)

    def _escolher_saida(self):
        p = filedialog.askdirectory(parent=self.winfo_toplevel(), initialdir=self.var_saida.get() or None)
        if p:
            self.var_saida.set(p)

    def salvar(self):
        if not self.itens:
            messagebox.showinfo("Salvar", "Abra um PDF primeiro.", parent=self.winfo_toplevel())
            return
        if self._ocupado:
            return
        if self._mb_bytes() and (self._job_partes or any(p["tam"] is None for p in self._partes)):
            self._gen += 1
            if self._job_partes:
                try:
                    self.after_cancel(self._job_partes)
                except Exception:
                    pass
                self._job_partes = None
            messagebox.showinfo("Salvar", "Aguarde o cálculo das partes terminar (a lista mostra os tamanhos) e clique de novo.",
                                parent=self.winfo_toplevel())
            self._calcular_partes()
            return
        if self.var_modo_salvar.get() == "cima":
            self._sobre = self._preparar_sobre()
            if not self._sobre:
                return
            pasta = os.path.dirname(self._sobre["orig"])
        else:
            self._sobre = None
            pasta = self._pasta_saida()
        try:
            os.makedirs(pasta, exist_ok=True)
        except Exception as e:
            messagebox.showerror("Salvar", f"Pasta de saída inválida:\n{e}", parent=self.winfo_toplevel())
            self._sobre = None
            return
        self._recalcular_camadas()
        itens = [dict(i) for i in self.itens]
        partes = [(p["nome"], list(p["pos"])) for p in self._partes]
        paths = list(self.fontes)
        self._ocupado = True
        self.btn_salvar.config(state="disabled")
        self.lbl_status.config(text="💾 salvando…" + (" (comprimindo as imagens — pode demorar)" if self._nivel() else ""))
        nivel = self._nivel()
        threading.Thread(target=self._trabalho_salvar, args=(itens, partes, paths, pasta, nivel, 0, self._opts_hig()),
                         daemon=True).start()

    def _trabalho_salvar(self, itens, partes, paths, pasta, nivel=None, mb=0, hig=None):
        docs, gerados, erro = {}, [], None
        self._hig_log = []
        try:
            for k, p in enumerate(self._caminhos_efetivos(paths, nivel)):
                docs[k] = fitz.open(p)
            pedacos = []
            for nome, pos in partes:
                if mb:
                    subs, _av = partir_por_mb(itens, pos, mb, docs)
                    pedacos.extend([(nome if len(subs) == 1 else f"{nome}_parte{i}", s) for i, s in enumerate(subs, 1)])
                else:
                    pedacos.append((nome, pos))
            for nome, pos in pedacos:
                base = nome_seguro(nome) or "parte"
                if self._sobre:                             # "por cima": grava ao lado e a tela principal troca depois
                    cand = self._sobre["tmp"]
                else:
                    cand, n = os.path.join(pasta, base + ".pdf"), 2
                    while os.path.exists(cand):             # nunca sobrescreve
                        cand = os.path.join(pasta, f"{base} ({n}).pdf")
                        n += 1
                d = montar_doc([itens[p] for p in pos], docs)
                try:
                    self._higienizar_doc(d, hig, os.path.basename(cand))
                    d.save(cand, garbage=4, deflate=True)
                finally:
                    d.close()
                gerados.append(cand)
        except Exception as e:
            erro = str(e)
        finally:
            for d in docs.values():
                try:
                    d.close()
                except Exception:
                    pass
        self._fila_res.put(("salvou", gerados, erro, pasta))

    def _registrar_log_salvar(self, gerados, erro, pasta):
        if not cpdf_logs:
            return
        try:
            r = cpdf_logs.Registro("Mesa visual", "salvar", MESA_VERSAO)
            r.escrever(f"Original: {self.arquivo}")
            r.escrever(f"Páginas na mesa: {len(self.itens)} · anotações em {sum(1 for i in self.itens if i.get('anot'))} página(s)")
            r.escrever(f"Pasta de saída: {pasta}")
            for g in gerados:
                r.escrever(f"✓ {os.path.basename(g)}")
            for linha in getattr(self, "_hig_log", []) or []:
                r.escrever(linha)
            if erro:
                r.escrever(f"❌ {erro}")
            r.fechar("ERRO: " + erro if erro else f"{len(gerados)} arquivo(s) salvo(s)")
        except Exception:
            pass

    def _fim_salvar(self, gerados, erro, pasta):
        self._registrar_log_salvar(gerados, erro, pasta)
        self._ocupado = False
        self.btn_salvar.config(state="normal")
        if self._sobre:
            self._concluir_sobre(self._sobre["tmp"], erro)
            self._atualizar_status()
            return
        if erro:
            messagebox.showerror("Salvar", f"Erro ao salvar:\n{erro}", parent=self.winfo_toplevel())
        else:
            self.modificado = False
            self._ultimo_salvamento = {"tipo": "copia", "gerados": list(gerados)}
            self._atualizar_btn_desf_salvar()
            def _tam(g):
                try:
                    return fmt_bytes(os.path.getsize(g))
                except OSError:
                    return "?"
            lista = "\n".join(f"• {os.path.basename(g)}  ({_tam(g)})" for g in gerados[:12]) + (f"\n… (+{len(gerados) - 12})" if len(gerados) > 12 else "")
            if getattr(self, "_hig_log", None):
                lista += "\n\n🧹 Higienizado (metadados/comentários/anexos/JavaScript removidos conforme as opções)."
            if messagebox.askyesno("Salvar", f"{len(gerados)} arquivo(s) salvo(s) em:\n{pasta}\n\n{lista}\n\nAbrir a pasta?",
                                   parent=self.winfo_toplevel()):
                try:
                    os.startfile(pasta)
                except Exception:
                    pass
        self._atualizar_status()


def _monitores():
    """[(x, y, largura, altura)] de cada monitor (Windows); [] se não der para saber."""
    try:
        import ctypes
        from ctypes import wintypes
        achados = []
        proc = ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.c_void_p, ctypes.c_void_p, ctypes.POINTER(wintypes.RECT), ctypes.c_double)

        def cb(_h, _dc, r, _p):
            achados.append((r.contents.left, r.contents.top, r.contents.right - r.contents.left, r.contents.bottom - r.contents.top))
            return 1
        ctypes.windll.user32.EnumDisplayMonitors(0, 0, proc(cb), 0)
        return achados
    except Exception:
        return []


def _visor_pdf(master, caminho, pagina=0):
    """Janela para ver uma página de um PDF ampliada (◀ ▶ trocam de página; +/− ou Ctrl+roda dão zoom)."""
    try:
        doc = fitz.open(caminho)
    except Exception as e:
        messagebox.showerror("Ampliar", f"Não consegui abrir:\n{e}", parent=master)
        return
    total = len(doc)
    est = {"p": max(0, min(pagina, total - 1)), "z": 1.0, "foto": None}
    win = tk.Toplevel(master)
    win.title(os.path.basename(caminho))
    win.geometry(f"{esc(860)}x{esc(900)}")
    barra = ttk.Frame(win)
    barra.pack(fill="x", padx=8, pady=6)
    lbl = ttk.Label(barra, text="")
    corpo = ttk.Frame(win)
    corpo.pack(fill="both", expand=True)
    cv = tk.Canvas(corpo, bg=_c("visor", "#4b5563"), highlightthickness=0)
    vsb = ttk.Scrollbar(corpo, orient="vertical", command=cv.yview)
    cv.configure(yscrollcommand=vsb.set)
    vsb.pack(side="right", fill="y")
    cv.pack(side="left", fill="both", expand=True)

    def desenhar():
        esc = est["z"] * 80 / 72
        pix = doc[est["p"]].get_pixmap(matrix=fitz.Matrix(esc, esc))
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        est["foto"] = ImageTk.PhotoImage(img)
        cv.delete("all")
        cv.create_image(max(0, (cv.winfo_width() - img.width) // 2), 0, image=est["foto"], anchor="nw")
        cv.configure(scrollregion=(0, 0, max(img.width, cv.winfo_width()), img.height))
        lbl.config(text=f"Página {est['p'] + 1} de {total}  ·  zoom {int(est['z'] * 100)}%")

    def ir(d):
        if 0 <= est["p"] + d < total:
            est["p"] += d
            cv.yview_moveto(0)
            desenhar()

    def zoom(f):
        est["z"] = max(0.3, min(5.0, est["z"] * f))
        desenhar()

    ttk.Button(barra, text="◀", width=3, command=lambda: ir(-1)).pack(side="left")
    ttk.Button(barra, text="▶", width=3, command=lambda: ir(1)).pack(side="left", padx=(2, 10))
    ttk.Button(barra, text="−", width=3, command=lambda: zoom(1 / 1.25)).pack(side="left")
    ttk.Button(barra, text="+", width=3, command=lambda: zoom(1.25)).pack(side="left", padx=(2, 10))
    lbl.pack(side="left")
    for tecla, d in (("<Left>", -1), ("<Right>", 1), ("<Prior>", -1), ("<Next>", 1)):
        win.bind(tecla, lambda e, d=d: ir(d))
    cv.bind("<MouseWheel>", lambda e: (zoom(1.1 if e.delta > 0 else 1 / 1.1) if (e.state & 0x4)
                                       else cv.yview_scroll(passos_roda(e), "units")))
    cv.bind("<Configure>", lambda e: desenhar())

    def fechar():
        try:
            doc.close()
        except Exception:
            pass
        win.destroy()
    win.protocol("WM_DELETE_WINDOW", fechar)
    win.after(60, desenhar)
    win.focus_set()


class JanelaOrigem(tk.Toplevel):
    """Janela do PDF DOADOR: aparece ao lado da mesa (ou na 2ª tela). Selecione páginas aqui e ARRASTE-as para a
    mesa, ou use os botões “Inserir” / “Substituir”."""

    LARGS = [80, 115, 155, 200]

    def __init__(self, mesa, caminho):
        super().__init__(mesa.winfo_toplevel())
        self.mesa = mesa
        self.caminho, self.doc, self.total = None, None, 0
        self.sel, self._ancora = set(), None
        self.idx_tam = 1
        self._cache, self._ids_img = {}, {}
        self._arrasto = None
        self._fantasma = None
        self._restaurar_principal = None
        self._job = None
        self._montar()
        self._posicionar()
        self.protocol("WM_DELETE_WINDOW", self._fechar)
        self.abrir(caminho)

    # ── interface ────────────────────────────────────────────────────────────
    def _montar(self):
        self.title("PDF doador")
        topo = ttk.Frame(self)
        topo.pack(fill="x", padx=8, pady=(8, 2))
        ttk.Button(topo, text="📂 Trocar PDF…", command=self._trocar).pack(side="left")
        self.lbl_nome = ttk.Label(topo, text="", style="Suave.TLabel")
        self.lbl_nome.pack(side="left", padx=10)
        ttk.Button(topo, text="＋", width=3, command=lambda: self._tamanho(+1)).pack(side="right")
        ttk.Button(topo, text="－", width=3, command=lambda: self._tamanho(-1)).pack(side="right", padx=2)
        ttk.Label(topo, text="Miniaturas:", style="Suave.TLabel").pack(side="right", padx=4)

        sel = ttk.Frame(self)
        sel.pack(fill="x", padx=8, pady=2)
        ttk.Label(sel, text="Selecionar:").pack(side="left")
        for texto, cmd in (("Todas", self.sel_todas), ("Nenhuma", self.sel_nenhuma),
                           ("Ímpares", lambda: self._sel_par(0)), ("Pares", lambda: self._sel_par(1))):
            ttk.Button(sel, text=texto, command=cmd).pack(side="left", padx=2)
        ttk.Label(sel, text="   ou digite as páginas:").pack(side="left")
        self.var_pags = tk.StringVar()
        e = ttk.Entry(sel, textvariable=self.var_pags, width=16)
        e.pack(side="left", padx=4)
        e.bind("<Return>", lambda ev: self._sel_texto())
        ttk.Button(sel, text="OK", width=4, command=self._sel_texto).pack(side="left")
        ttk.Label(sel, text="ex.: 49  ·  3-5, 49", style="Suave.TLabel").pack(side="left", padx=6)

        acao = ttk.Frame(self)
        acao.pack(fill="x", padx=8, pady=(2, 2))
        b1 = ttk.Button(acao, text="➕ Inserir as selecionadas na mesa", command=self._inserir)
        try:
            b1.configure(style="Accent.TButton")
        except Exception:
            pass
        b1.pack(side="left")
        ttk.Button(acao, text="🔁 Substituir as selecionadas da mesa por estas", command=self._substituir).pack(side="left", padx=8)
        ttk.Label(self, style="Suave.TLabel", wraplength=esc(700), justify="left",
                  text="Clique para selecionar (Ctrl/Shift para várias) e ARRASTE as páginas para a janela da mesa — a linha vermelha mostra onde "
                       "entram.  “Inserir” coloca depois da página selecionada na mesa (ou no fim).  Duplo clique amplia."
                  ).pack(anchor="w", padx=10, pady=(0, 4))

        corpo = ttk.Frame(self)
        corpo.pack(fill="both", expand=True, padx=8, pady=4)
        self.cv = tk.Canvas(corpo, bg=_c("canvas", "#e9edf5"), highlightthickness=0)
        vsb = ttk.Scrollbar(corpo, orient="vertical", command=self.cv.yview)
        self.cv.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.cv.pack(side="left", fill="both", expand=True)
        self.cv.bind("<Configure>", lambda e: self._redesenho_agendado())
        self.cv.bind("<ButtonPress-1>", self._apertou)
        self.cv.bind("<B1-Motion>", self._moveu)
        self.cv.bind("<ButtonRelease-1>", self._soltou)
        self.cv.bind("<Double-Button-1>", self._duplo)
        self.cv.bind("<MouseWheel>", lambda e: (self._tamanho(+1 if e.delta > 0 else -1) if (e.state & 0x4)
                                                else (self.cv.yview_scroll(passos_roda(e), "units"), self._agendar_fila())))
        self.cv.bind("<Control-a>", lambda e: self.sel_todas())
        self.lbl_status = ttk.Label(self, text="", style="Suave.TLabel")
        self.lbl_status.pack(fill="x", padx=10, pady=(0, 6))

    def _posicionar(self):
        """2ª tela, se houver; senão divide a tela: mesa à esquerda, doador à direita."""
        principal = self.mesa.winfo_toplevel()
        try:
            principal.update_idletasks()
            cx = principal.winfo_rootx() + principal.winfo_width() // 2
            cy = principal.winfo_rooty() + principal.winfo_height() // 2
            monitores = _monitores()
            atual = next((m for m in monitores if m[0] <= cx < m[0] + m[2] and m[1] <= cy < m[1] + m[3]), None)
            outros = [m for m in monitores if m != atual]
            if outros:
                x, y, w, h = outros[0]
                self.geometry(f"{w - 80}x{h - 120}+{x + 40}+{y + 40}")
                self.update_idletasks()
                self.state("zoomed")
                return
            if atual is None:
                x, y, w, h = 0, 0, self.winfo_screenwidth(), self.winfo_screenheight()
            else:
                x, y, w, h = atual
            util_h = h - 48                                        # barra de tarefas
            estado = principal.state()
            self._restaurar_principal = (estado, principal.geometry())
            principal.state("normal")
            principal.geometry(f"{int(w * 0.58)}x{util_h}+{x}+{y}")
            self.geometry(f"{w - int(w * 0.58)}x{util_h}+{x + int(w * 0.58)}+{y}")
        except Exception:
            self.geometry(f"{esc(800)}x{esc(800)}")

    def _fechar(self):
        self._limpar_fantasma()
        try:
            self.mesa.mostrar_indicador(None)
        except Exception:
            pass
        if self._restaurar_principal:
            estado, geo = self._restaurar_principal
            try:
                principal = self.mesa.winfo_toplevel()
                if estado == "zoomed":
                    principal.state("zoomed")
                else:
                    principal.geometry(geo)
            except Exception:
                pass
        try:
            if self.doc:
                self.doc.close()
        except Exception:
            pass
        self.destroy()

    # ── arquivo ──────────────────────────────────────────────────────────────
    def _trocar(self):
        p = filedialog.askopenfilename(parent=self, title="PDF doador (ou imagem)", filetypes=TIPOS_ENTRADA)
        if p:
            self.abrir(p)

    def abrir(self, caminho):
        try:
            caminho = self.mesa._para_pdf(caminho)          # imagem → PDF temporário
            doc = fitz.open(caminho)
            if doc.needs_pass:
                raise ValueError("O PDF tem senha.")
            n = len(doc)
        except Exception as e:
            messagebox.showerror("PDF doador", f"Não consegui abrir:\n{e}", parent=self)
            return
        if self.doc:
            try:
                self.doc.close()
            except Exception:
                pass
        self.doc, self.caminho, self.total = doc, caminho, n
        self.sel, self._ancora = set(), None
        self._cache.clear()
        self.title(f"PDF doador — {os.path.basename(caminho)}")
        self.lbl_nome.config(text=f"{os.path.basename(caminho)}  ·  {n} página(s)")
        self.cv.yview_moveto(0)
        self._redesenhar()

    # ── seleção ──────────────────────────────────────────────────────────────
    def sel_todas(self):
        self.sel = set(range(self.total))
        self._redesenhar()

    def sel_nenhuma(self):
        self.sel = set()
        self._redesenhar()

    def _sel_par(self, resto):
        self.sel = {i for i in range(self.total) if i % 2 == resto}
        self._redesenhar()

    def _sel_texto(self):
        try:
            self.sel = set(parse_paginas(self.var_pags.get(), self.total))
        except ValueError as e:
            messagebox.showerror("Páginas", str(e), parent=self)
            return
        self._redesenhar()
        if self.sel:
            self._rolar_ate(min(self.sel))

    def _novos_itens(self):
        f = self.mesa._indice_fonte(self.caminho)
        return [self.mesa._novo_item(f, p) for p in sorted(self.sel)]

    def _inserir(self):
        if not self.sel:
            messagebox.showinfo("Inserir", "Selecione primeiro as páginas deste PDF.", parent=self)
            return
        pos = (max(self.mesa.sel) + 1) if self.mesa.sel else len(self.mesa.itens)
        self.mesa.inserir_itens(self._novos_itens(), pos)
        self.lbl_status.config(text=f"✔ {len(self.sel)} página(s) inserida(s) na mesa.")

    def _substituir(self):
        if not self.sel:
            messagebox.showinfo("Substituir", "Selecione primeiro as páginas deste PDF.", parent=self)
            return
        if self.mesa.substituir_itens(self._novos_itens()):
            self.lbl_status.config(text=f"✔ páginas da mesa substituídas por {len(self.sel)} página(s) deste PDF.")

    # ── desenho ──────────────────────────────────────────────────────────────
    def _geom(self):
        self._larg = self.LARGS[self.idx_tam]
        self._alt = int(self._larg * 1.42)
        self._cw, self._ch = self._larg + 18, self._alt + 30
        self._cols = max(1, max(self.cv.winfo_width(), self._cw) // self._cw)

    def _origem_cel(self, i):
        return (i % self._cols) * self._cw + 6, (i // self._cols) * self._ch + 6

    def _tamanho(self, d):
        novo = max(0, min(len(self.LARGS) - 1, self.idx_tam + d))
        if novo != self.idx_tam:
            self.idx_tam = novo
            self._cache.clear()
            self._redesenhar()

    def _redesenho_agendado(self):
        if self._job:
            try:
                self.after_cancel(self._job)
            except Exception:
                pass
        self._job = self.after(120, self._redesenhar)

    def _redesenhar(self):
        self._job = None
        if not self.doc:
            return
        topo = self.cv.yview()[0]
        self._geom()
        self.cv.delete("all")
        self._ids_img = {}
        L, A = self._larg, self._alt
        for i in range(self.total):
            x0, y0 = self._origem_cel(i)
            s = i in self.sel
            self.cv.create_rectangle(x0, y0, x0 + self._cw - 8, y0 + self._ch - 6, fill=_c("selecao", "#dbeafe") if s else _c("cartao", "#ffffff"),
                                     outline=_c("selecao_borda", "#2563eb") if s else _c("pagina_borda", "#cbd5e1"), width=3 if s else 1)
            foto = self._cache.get((i, L))
            self._ids_img[i] = self.cv.create_image(x0 + 4 + L // 2 + 2, y0 + 4 + A // 2, image=foto if foto else "", anchor="center")
            self.cv.create_text(x0 + 6, y0 + A + 10, anchor="nw", text=f"p. {i + 1}", font=(FONTE, 10, "bold"), fill=_c("texto", "#1f2937"))
        linhas = (self.total + self._cols - 1) // self._cols
        self.cv.configure(scrollregion=(0, 0, self._cols * self._cw + 10, linhas * self._ch + 20))
        self.cv.yview_moveto(topo)
        self.lbl_status.config(text=f"{len(self.sel)} página(s) selecionada(s) de {self.total}")
        self._agendar_fila()

    def _agendar_fila(self):
        if getattr(self, "_fila_job", None):
            return
        self._fila_job = self.after(5, self._fila)

    def _visiveis(self):
        y0 = self.cv.canvasy(0)
        y1 = self.cv.canvasy(self.cv.winfo_height())
        return range(max(0, int(y0 // self._ch) * self._cols), min(self.total, (int(y1 // self._ch) + 1) * self._cols))

    def _fila(self):
        self._fila_job = None
        if not self.winfo_exists() or not self.doc:
            return
        vis = self._visiveis()
        alvo = [i for i in vis if (i, self._larg) not in self._cache]
        if not alvo:
            extra = range(vis.stop, min(self.total, vis.stop + (vis.stop - vis.start)))
            alvo = [i for i in extra if (i, self._larg) not in self._cache]
        for i in alvo[:4]:
            try:
                pg = self.doc[i]
                z = min(self._larg / pg.rect.width, self._alt / pg.rect.height)
                pix = pg.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)
                foto = ImageTk.PhotoImage(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
                self._cache[(i, self._larg)] = foto
                if i in self._ids_img:
                    self.cv.itemconfig(self._ids_img[i], image=foto)
            except Exception:
                self._cache[(i, self._larg)] = None
        if len(alvo) > 4:
            self._fila_job = self.after(5, self._fila)

    def _rolar_ate(self, pos):
        total = (self.total + self._cols - 1) // self._cols * self._ch + 20
        self.cv.yview_moveto(max(0.0, ((pos // self._cols) * self._ch - 20) / max(1, total)))
        self._agendar_fila()

    # ── mouse / arrastar para a mesa ─────────────────────────────────────────
    def _em(self, ev):
        cx, cy = self.cv.canvasx(ev.x), self.cv.canvasy(ev.y)
        col, lin = int(cx // self._cw), int(cy // self._ch)
        i = lin * self._cols + col
        return i if (0 <= col < self._cols and lin >= 0 and 0 <= i < self.total) else None

    def _apertou(self, ev):
        i = self._em(ev)
        if i is None:
            if not (ev.state & 0x5):
                self.sel = set()
                self._redesenhar()
            return
        ctrl, shift = bool(ev.state & 0x4), bool(ev.state & 0x1)
        if shift and self._ancora is not None:
            a, b = sorted((self._ancora, i))
            self.sel = (self.sel | set(range(a, b + 1))) if ctrl else set(range(a, b + 1))
        elif ctrl:
            self.sel ^= {i}
            self._ancora = i
        else:
            if i not in self.sel:
                self.sel = {i}
            self._ancora = i
        self._arrasto = {"i": i, "x": ev.x_root, "y": ev.y_root, "movendo": False, "pos": None, "ctrl": ctrl or shift}
        self._redesenhar()

    def _moveu(self, ev):
        a = self._arrasto
        if not a or not self.sel:
            return
        if not a["movendo"] and abs(ev.x_root - a["x"]) + abs(ev.y_root - a["y"]) > 8:
            a["movendo"] = True
            self._criar_fantasma()
        if not a["movendo"]:
            return
        if self._fantasma:
            self._fantasma.geometry(f"+{ev.x_root + 14}+{ev.y_root + 14}")
        self.mesa.autorolar_ponteiro(ev.x_root, ev.y_root)
        a["pos"] = self.mesa.posicao_por_ponteiro(ev.x_root, ev.y_root)
        self.mesa.mostrar_indicador(a["pos"])
        # rolar a própria janela se o ponteiro encostar nas bordas
        y0 = self.cv.winfo_rooty()
        if y0 <= ev.y_root < y0 + 24:
            self.cv.yview_scroll(-1, "units")
        elif y0 + self.cv.winfo_height() - 24 < ev.y_root <= y0 + self.cv.winfo_height():
            self.cv.yview_scroll(1, "units")

    def _soltou(self, ev):
        a, self._arrasto = self._arrasto, None
        self._limpar_fantasma()
        self.mesa.mostrar_indicador(None)
        if not a:
            return
        if a["movendo"]:
            pos = self.mesa.posicao_por_ponteiro(ev.x_root, ev.y_root)
            if pos is not None and self.sel:
                self.mesa.inserir_itens(self._novos_itens(), pos)
                self.lbl_status.config(text=f"✔ {len(self.sel)} página(s) inseridas na mesa (posição {pos + 1}).")
        elif not a["ctrl"] and len(self.sel) > 1 and a["i"] in self.sel:
            self.sel = {a["i"]}
            self._redesenhar()

    def _criar_fantasma(self):
        self._limpar_fantasma()
        g = tk.Toplevel(self)
        g.overrideredirect(True)
        try:
            g.attributes("-topmost", True)
            g.attributes("-alpha", 0.8)
        except Exception:
            pass
        tk.Label(g, text=f"📄 {len(self.sel)} página(s)", bg=_c("acento", "#2563eb"), fg=_c("acento_txt", "#ffffff"), padx=10, pady=6,
                 font=(FONTE, 10, "bold")).pack()
        self._fantasma = g

    def _limpar_fantasma(self):
        if self._fantasma is not None:
            try:
                self._fantasma.destroy()
            except Exception:
                pass
            self._fantasma = None

    def _duplo(self, ev):
        i = self._em(ev)
        if i is not None and self.caminho:
            _visor_pdf(self, self.caminho, i)


class JanelaNomearPartes(tk.Toplevel):
    """Dar nome a todas as partes de uma vez: tabela editável + padrão ({n}, {arquivo}…) + 1ª linha de texto de cada parte
    + título do marcador + lista colada. Só vale ao clicar em “Aplicar” (e entra no histórico de desfazer)."""

    def __init__(self, mesa):
        super().__init__(mesa.winfo_toplevel())
        self.mesa = mesa
        self.title("Nomear as partes")
        self.transient(mesa.winfo_toplevel())
        self.geometry(f"{esc(760)}x{esc(600)}")
        self.partes = [{"pos": g, "nome": n, "orig": n} for n, g in mesa._info_partes()]
        ttk.Label(self, text="Nomes dos arquivos que serão salvos (sem “.pdf”). Dê 2 cliques num nome para editar, ou use os atalhos abaixo.",
                  wraplength=esc(720), justify="left").pack(anchor="w", padx=14, pady=(12, 6))

        fp = ttk.LabelFrame(self, text=" Padrão para todas as partes ")
        fp.pack(fill="x", padx=14, pady=(0, 6))
        fp.columnconfigure(0, weight=1)
        self.var_padrao = tk.StringVar(value="{arquivo} - Parte {n}")
        ent = ttk.Entry(fp, textvariable=self.var_padrao)
        ent.grid(row=0, column=0, sticky="ew", padx=(8, 6), pady=(6, 2))
        ttk.Button(fp, text="Aplicar a todas", command=self.aplicar_padrao).grid(row=0, column=1, padx=(0, 8), pady=(6, 2))
        ttk.Label(fp, style="Suave.TLabel", text="Variáveis: {n} = 1, 2, 3 · {nn} = 01, 02 · {arquivo} = nome base · {inicio} e {fim} = 1ª e última página · "
                                                 "{paginas} = 1–5", wraplength=esc(700), justify="left").grid(
            row=1, column=0, columnspan=2, sticky="w", padx=8, pady=(0, 6))
        ent.bind("<Return>", lambda e: self.aplicar_padrao())

        fb = ttk.Frame(self)
        fb.pack(fill="x", padx=14, pady=(0, 6))
        for rot, cmd, dica in (("🔤 Pela 1ª linha de texto", self.pelo_texto, "Usa a primeira linha de texto da 1ª página de cada parte (só PDF digital; em escaneado use antes o OCR)."),
                               ("🔖 Pelo marcador", self.pelo_marcador, "Usa o título do marcador (sumário lateral) que aponta para a 1ª página de cada parte."),
                               ("📋 Colar lista…", self.colar_lista, "Cola nomes, um por linha, na ordem das partes."),
                               ("↺ Nomes padrão", self.restaurar, "Volta aos nomes automáticos (nome base + parte N).")):
            b = ttk.Button(fb, text=rot, command=cmd)
            b.pack(side="left", padx=(0, 6))
            _Dica(b, dica)

        fr = ttk.Frame(self)
        fr.pack(fill="both", expand=True, padx=14)
        self.tv = ttk.Treeview(fr, columns=("n", "pags", "nome"), show="headings", height=10, selectmode="browse")
        for c, t, w, a in (("n", "Parte", 54, "center"), ("pags", "Páginas", 110, "w"), ("nome", "Nome do arquivo (2 cliques edita)", 520, "w")):
            self.tv.heading(c, text=t)
            self.tv.column(c, width=esc(w), anchor=a, stretch=(c == "nome"))
        sb = ttk.Scrollbar(fr, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tv.pack(side="left", fill="both", expand=True)
        self.tv.bind("<Double-1>", self._duplo)
        self.lbl = ttk.Label(self, text="", style="Suave.TLabel", wraplength=esc(720), justify="left")
        self.lbl.pack(anchor="w", padx=14, pady=(4, 0))
        rod = ttk.Frame(self)
        rod.pack(fill="x", padx=14, pady=10)
        b_ok = ttk.Button(rod, text="✔ Aplicar nomes", command=self.aplicar)
        try:
            b_ok.configure(style="Accent.TButton")
        except Exception:
            pass
        b_ok.pack(side="right")
        ttk.Button(rod, text="Cancelar", command=self.destroy).pack(side="right", padx=6)
        b_cad = ttk.Button(rod, text="Códigos → nomes (cadastro)…", command=self._com_cadastro)
        b_cad.pack(side="left")
        _Dica(b_cad, "Cola uma lista de códigos e troca cada um pelo nome da pessoa, pelo cadastro (planilha).")
        self.bind("<Escape>", lambda e: self.destroy())
        self._redesenhar()
        self.grab_set()

    # ── tabela ───────────────────────────────────────────────────────────────
    def _redesenhar(self, manter=None):
        self.tv.delete(*self.tv.get_children())
        for k, p in enumerate(self.partes):
            self.tv.insert("", "end", iid=str(k), values=(k + 1, rotulo_pos(p["pos"]) + f"  ({len(p['pos'])})", p["nome"]))
        nomes = [p["nome"].lower() for p in self.partes]
        rep = len(nomes) - len(set(nomes))
        self.lbl.config(text=(f"⚠ {rep} nome(s) repetido(s): ao salvar, os repetidos ganham “ (2)”, “ (3)”…" if rep else
                              f"{len(self.partes)} parte(s)."))
        if manter is not None and str(manter) in self.tv.get_children():
            self.tv.selection_set(str(manter))

    def _duplo(self, ev):
        iid = self.tv.identify_row(ev.y)
        if not iid or self.tv.identify_column(ev.x) != "#3":
            return
        caixa = self.tv.bbox(iid, "#3")
        if not caixa:
            return
        x, y, w, h = caixa
        ent = ttk.Entry(self.tv)
        ent.place(x=x, y=y, width=w, height=h)
        ent.insert(0, self.partes[int(iid)]["nome"])
        ent.focus_set()
        ent.select_range(0, "end")
        feito = {"v": False}

        def fechar(gravar):
            if feito["v"]:
                return
            feito["v"] = True
            texto = ent.get() if gravar else None
            ent.destroy()
            if texto is not None:
                novo = self.mesa._nome_limpo(texto)
                if novo:
                    self.partes[int(iid)]["nome"] = novo
                self._redesenhar(iid)
        ent.bind("<Return>", lambda e: fechar(True))
        ent.bind("<FocusOut>", lambda e: fechar(True))
        ent.bind("<Escape>", lambda e: fechar(False))

    # ── atalhos de nomeação ──────────────────────────────────────────────────
    def aplicar_padrao(self):
        modelo = self.var_padrao.get().strip()
        if not modelo:
            return
        base = nome_seguro(self.mesa.var_base.get()) or "documento"
        for k, p in enumerate(self.partes):
            nome = (modelo.replace("{nn}", f"{k + 1:02d}").replace("{n}", str(k + 1)).replace("{arquivo}", base)
                    .replace("{inicio}", str(p["pos"][0] + 1)).replace("{fim}", str(p["pos"][-1] + 1))
                    .replace("{paginas}", rotulo_pos(p["pos"])))
            nome = self.mesa._nome_limpo(nome)
            if nome:
                p["nome"] = nome
        self._redesenhar()

    def _primeiro_item(self, pos):
        for q in pos:
            it = self.mesa.itens[q]
            if not it.get("branca"):
                return it
        return None

    def pelo_texto(self):
        sem = 0
        for p in self.partes:
            it = self._primeiro_item(p["pos"])
            linha = ""
            if it is not None:
                try:
                    texto = self.mesa._doc(it["f"])[it["p"]].get_text() or ""
                except Exception:
                    texto = ""
                for l in texto.splitlines():
                    l = re.sub(r"\s+", " ", l).strip()
                    if len(re.sub(r"[\W_]+", "", l)) >= 3:
                        linha = l
                        break
            linha = self.mesa._nome_limpo(linha[:80].strip(" .-–—:;,"))
            if linha:
                p["nome"] = linha
            else:
                sem += 1
        self._redesenhar()
        if sem:
            self.lbl.config(text=f"⚠ {sem} parte(s) sem texto digital na 1ª página (mantive o nome). Em PDF escaneado use antes o OCR.")

    def pelo_marcador(self):
        sem = 0
        for p in self.partes:
            it = self._primeiro_item(p["pos"])
            titulo = ""
            if it is not None:
                try:
                    toc = self.mesa._doc(it["f"]).get_toc(simple=True)
                    cand = [(nivel, t) for nivel, t, pg in toc if pg - 1 == it["p"]]
                    if cand:
                        titulo = sorted(cand, key=lambda c: c[0])[0][1]
                except Exception:
                    titulo = ""
            titulo = self.mesa._nome_limpo(titulo)
            if titulo:
                p["nome"] = titulo
            else:
                sem += 1
        self._redesenhar()
        if sem:
            self.lbl.config(text=f"⚠ {sem} parte(s) sem marcador na 1ª página (mantive o nome).")

    def colar_lista(self):
        win = tk.Toplevel(self)
        win.title("Colar lista de nomes")
        win.transient(self)
        ttk.Label(win, text=f"Um nome por linha, na ordem das partes ({len(self.partes)} parte(s)). Linha em branco mantém o nome:").pack(
            anchor="w", padx=12, pady=(12, 4))
        txt = tk.Text(win, width=60, height=min(16, max(6, len(self.partes) + 1)), font=("Consolas", 10), wrap="none", undo=True)
        txt.pack(fill="both", expand=True, padx=12)
        txt.insert("1.0", "\n".join(p["nome"] for p in self.partes))
        txt.focus_set()

        def ok():
            linhas = txt.get("1.0", "end").splitlines()
            for k, p in enumerate(self.partes):
                if k < len(linhas):
                    novo = self.mesa._nome_limpo(linhas[k])
                    if novo:
                        p["nome"] = novo
            win.destroy()
            self._redesenhar()
        rod = ttk.Frame(win)
        rod.pack(fill="x", padx=12, pady=10)
        ttk.Button(rod, text="OK", command=ok).pack(side="right")
        ttk.Button(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=6)
        win.grab_set()

    def restaurar(self):
        padrao = self.mesa._nomes_padrao(len(self.partes))
        for k, p in enumerate(self.partes):
            p["nome"] = padrao[k]
        self._redesenhar()

    def _com_cadastro(self):
        self.destroy()
        self.mesa.nomear_por_lista()

    def aplicar(self):
        novos = {}
        padrao = self.mesa._nomes_padrao(len(self.partes))
        for k, p in enumerate(self.partes):
            if p["nome"] != p["orig"]:
                novos[self.mesa._chave_nome(p["pos"])] = "" if p["nome"] == padrao[k] else p["nome"]     # nome padrão = sem nome próprio
        self.destroy()
        if novos:
            self.mesa._aplicar_nomes(novos)
            self.mesa._toast(f"✎ {len(novos)} parte(s) renomeada(s).")


class JanelaCamadas(tk.Toplevel):
    """Lista das camadas automáticas da mesa (numeração, Bates, carimbo, timbre). Cada mudança aparece na hora nas miniaturas."""

    def __init__(self, mesa):
        super().__init__(mesa.winfo_toplevel())
        self.mesa = mesa
        self.title("Numerar / carimbar / papel timbrado")
        self.transient(mesa.winfo_toplevel())
        self.geometry(f"{esc(600)}x{esc(430)}")
        ttk.Label(self, text="O que será escrito nas páginas ao salvar ou enviar (as miniaturas mostram o resultado). "
                             "O PDF original não é alterado.", wraplength=esc(520), justify="left").pack(anchor="w", padx=12, pady=(10, 4))
        corpo = ttk.Frame(self)
        corpo.pack(fill="both", expand=True, padx=12)
        self.lb = tk.Listbox(corpo, activestyle="dotbox", exportselection=False, font=(FONTE, 10))
        sb = ttk.Scrollbar(corpo, orient="vertical", command=self.lb.yview)
        self.lb.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.lb.pack(side="left", fill="both", expand=True)
        self.lb.bind("<Double-Button-1>", lambda e: self.editar())
        self.lb.bind("<Delete>", lambda e: self.remover())
        add = ttk.Frame(self)
        add.pack(fill="x", padx=12, pady=(8, 0))
        ttk.Label(add, text="Adicionar:").pack(side="left")
        for tipo, rot in (("numerar", "Numeração"), ("bates", "Bates"), ("carimbo", "Carimbo"), ("timbre", "Timbre")):
            ttk.Button(add, text="+ " + rot, command=lambda t=tipo: self.adicionar(t)).pack(side="left", padx=(6, 0))
        acao = ttk.Frame(self)
        acao.pack(fill="x", padx=12, pady=10)
        ttk.Button(acao, text="Editar…", command=self.editar).pack(side="left")
        ttk.Button(acao, text="Remover", command=self.remover).pack(side="left", padx=6)
        ttk.Button(acao, text="Remover todas", command=self.limpar).pack(side="left")
        b = ttk.Button(acao, text="Fechar", command=self.destroy)
        b.pack(side="right")
        self.bind("<Escape>", lambda e: self.destroy())
        self._atualizar()

    def _atualizar(self, selecionar=None):
        self.lb.delete(0, "end")
        for c in self.mesa.camadas:
            self.lb.insert("end", "   " + descrever_camada(c))
        if not self.mesa.camadas:
            self.lb.insert("end", "   (nada ainda — use os botões “+” abaixo)")
        elif selecionar is not None:
            self.lb.selection_set(selecionar)
            self.lb.see(selecionar)

    def _indice(self):
        sel = self.lb.curselection()
        return sel[0] if (sel and sel[0] < len(self.mesa.camadas)) else None

    def adicionar(self, tipo):
        cam = dict(CAMADA_PADRAO[tipo], tipo=tipo, ativa=True)
        if tipo == "numerar" and any(c["tipo"] == "numerar" for c in self.mesa.camadas):
            cam["pos"] = "Inferior centro"
        self.mesa.camadas.append(cam)
        self._atualizar(len(self.mesa.camadas) - 1)
        self.mesa._camadas_mudaram()
        FormCamada(self, cam, novo=True)

    def editar(self):
        i = self._indice()
        if i is None:
            return
        FormCamada(self, self.mesa.camadas[i], novo=False)

    def remover(self):
        i = self._indice()
        if i is None:
            return
        del self.mesa.camadas[i]
        self._atualizar()
        self.mesa._camadas_mudaram()

    def limpar(self):
        if self.mesa.camadas and messagebox.askyesno("Numerar / carimbar", "Remover todas as camadas?", parent=self):
            self.mesa.camadas.clear()
            self._atualizar()
            self.mesa._camadas_mudaram()


class FormCamada(tk.Toplevel):
    """Formulário de UMA camada. Tudo o que se muda vale na hora (prévia nas miniaturas); Cancelar volta ao que era."""

    def __init__(self, lista, cam, novo=False):
        super().__init__(lista)
        self.lista, self.mesa, self.cam, self.novo = lista, lista.mesa, cam, novo
        self._orig = dict(cam)
        self.title(TIPOS_CAMADA[cam["tipo"]])
        self.transient(lista)
        self.vars = {}
        tipo = cam["tipo"]
        corpo = ttk.Frame(self)
        corpo.pack(fill="both", expand=True, padx=14, pady=10)
        corpo.columnconfigure(1, weight=1)
        self._lin = 0

        def campo(chave, rotulo, widget, dica=""):
            ttk.Label(corpo, text=rotulo).grid(row=self._lin, column=0, sticky="w", pady=3, padx=(0, 8))
            widget.grid(row=self._lin, column=1, sticky="ew", pady=3)
            if dica:
                self._lin += 1
                ttk.Label(corpo, text=dica, style="Suave.TLabel", wraplength=esc(330), justify="left").grid(
                    row=self._lin, column=1, sticky="w")
            self._lin += 1

        def texto(chave, rotulo, dica=""):
            v = tk.StringVar(value=str(cam.get(chave, "")))
            self.vars[chave] = v
            campo(chave, rotulo, ttk.Entry(corpo, textvariable=v), dica)

        def numero(chave, rotulo, de, ate, dica=""):
            v = tk.StringVar(value=str(cam.get(chave, de)))
            self.vars[chave] = v
            campo(chave, rotulo, ttk.Spinbox(corpo, from_=de, to=ate, textvariable=v, width=8), dica)

        def escolha(chave, rotulo, valores):
            v = tk.StringVar(value=str(cam.get(chave, valores[0])))
            self.vars[chave] = v
            campo(chave, rotulo, ttk.Combobox(corpo, textvariable=v, values=valores, state="readonly"))

        def marca(chave, rotulo):
            v = tk.BooleanVar(value=bool(cam.get(chave, False)))
            self.vars[chave] = v
            campo(chave, "", ttk.Checkbutton(corpo, text=rotulo, variable=v))

        if tipo == "numerar":
            texto("modelo", "Texto:", "{n} = número da folha · {total} = última folha. Ex.: “fls. {n}/{total}”")
            numero("inicio", "Começar em:", 0, 99999)
        elif tipo == "bates":
            texto("prefixo", "Prefixo:", "Ex.: PROC-  (vira PROC-000001, PROC-000002…)")
            texto("sufixo", "Sufixo:")
            numero("digitos", "Dígitos:", 1, 12)
            numero("inicio", "Começar em:", 0, 9999999)
        elif tipo == "carimbo":
            texto("modelo", "Texto:", "Pode usar {data} {hora} {arquivo} {pagina} {total}. Ex.: “CÓPIA {data}”, “CONFIDENCIAL”")
        elif tipo == "timbre":
            v = tk.StringVar(value=cam.get("arq", ""))
            self.vars["arq"] = v
            fr = ttk.Frame(corpo)
            fr.columnconfigure(0, weight=1)
            ttk.Entry(fr, textvariable=v).grid(row=0, column=0, sticky="ew")
            ttk.Button(fr, text="Escolher…", command=self._escolher_timbre).grid(row=0, column=1, padx=(6, 0))
            campo("arq", "PDF do timbre:", fr, "Usa a 1ª página desse PDF em cada página. “Por trás” só aparece onde a página "
                                               "é transparente; em páginas escaneadas use “por cima”.")
            marca("atras", "Colocar por trás do conteúdo (desmarcado = por cima)")
        if tipo != "timbre":
            escolha("pos", "Posição:", _extras.POSICOES)
            numero("tam", "Tamanho da letra:", 6, 150)
            escolha("cor", "Cor:", list(_extras.CORES))
        if tipo in ("numerar", "bates"):
            marca("fundo", "Fundo branco atrás do número (garante a leitura)")
        if tipo == "carimbo":
            numero("opac", "Opacidade (%):", 5, 100)
            numero("angulo", "Inclinação (graus):", -90, 90)
        self._rot_paginas = {v: k for k, v in PAGINAS_CAMADA.items()}
        vp = tk.StringVar(value=PAGINAS_CAMADA.get(cam.get("paginas", "todas"), PAGINAS_CAMADA["todas"]))
        self.vars["paginas"] = vp
        campo("paginas", "Em quais páginas:", ttk.Combobox(corpo, textvariable=vp, values=list(PAGINAS_CAMADA.values()), state="readonly"))
        if tipo in ("numerar", "bates"):
            marca("por_parte", "Recomeçar a contagem em cada parte (onde há corte ✂)")
        rod = ttk.Frame(self)
        rod.pack(fill="x", padx=14, pady=(0, 10))
        b = ttk.Button(rod, text="OK", command=self._ok)
        try:
            b.configure(style="Accent.TButton")
        except Exception:
            pass
        b.pack(side="right")
        ttk.Button(rod, text="Cancelar", command=self._cancelar).pack(side="right", padx=6)
        self.protocol("WM_DELETE_WINDOW", self._cancelar)
        for k, v in self.vars.items():
            v.trace_add("write", lambda *_a, k=k: self._mudou(k))
        self.geometry(f"+{lista.winfo_rootx() + 40}+{lista.winfo_rooty() + 40}")

    def _escolher_timbre(self):
        p = filedialog.askopenfilename(parent=self, title="PDF do papel timbrado", filetypes=[("PDF", "*.pdf")])
        if p:
            self.vars["arq"].set(p)

    def _ler(self, mudou=None):
        """Passa o que está no formulário para o dicionário da camada (valores inválidos são ignorados até corrigir)."""
        for k, v in self.vars.items():
            try:
                val = v.get()
            except tk.TclError:
                continue
            if k == "paginas":
                val = self._rot_paginas.get(val, "todas")
                if val == "selecionadas":
                    if mudou == "paginas" or not self.cam.get("ids"):      # guarda quais páginas estavam selecionadas ao escolher
                        self.cam["ids"] = [self.mesa.itens[p].get("id") for p in sorted(self.mesa.sel) if p < len(self.mesa.itens)]
                    if not self.cam["ids"]:
                        messagebox.showinfo("Numerar / carimbar", "Selecione antes as páginas na mesa (clique nelas).", parent=self)
                        val = "todas"
                        self.vars["paginas"].set(PAGINAS_CAMADA["todas"])
            elif k in ("inicio", "digitos", "tam", "opac", "angulo"):
                try:
                    val = int(float(str(val).replace(",", ".")))
                except ValueError:
                    continue
            self.cam[k] = val

    def _posicao(self):
        return next((i for i, c in enumerate(self.mesa.camadas) if c is self.cam), None)

    def _mudou(self, chave):
        self._ler(chave)
        self.lista._atualizar(self._posicao())
        self.mesa._camadas_mudaram()

    def _ok(self):
        self._ler()
        if self.cam["tipo"] == "timbre" and not os.path.isfile(self.cam.get("arq", "")):
            messagebox.showinfo("Papel timbrado", "Escolha o PDF do papel timbrado.", parent=self)
            return
        self.destroy()

    def _cancelar(self):
        if self.novo:
            i = self._posicao()
            if i is not None:
                del self.mesa.camadas[i]
        else:
            self.cam.clear()
            self.cam.update(self._orig)
        self.lista._atualizar()
        self.mesa._camadas_mudaram()
        self.destroy()


class JanelaAnotar(tk.Toplevel):
    """Escreve TEXTO, CARIMBO ou ASSINATURA (imagem) numa página da mesa. Clique na página para colocar; use
    “Mover / apagar” para arrastar ou remover. O PDF original nunca é alterado: as anotações valem para o que você salvar."""

    CARIMBOS = [("APROVADO", "#15803d"), ("REPROVADO", "#b91c1c"), ("CÓPIA", "#1d4ed8"), ("ORIGINAL", "#1d4ed8"),
                ("CONFIDENCIAL", "#b91c1c"), ("PAGO", "#15803d"), ("RECEBIDO", "#15803d"), ("URGENTE", "#b91c1c"),
                ("{DATA}", "#374151")]
    OX, OY = 14, 14                                    # margem da página dentro da área de desenho

    def __init__(self, mesa, pos):
        super().__init__(mesa.winfo_toplevel())
        self.mesa, self.pos = mesa, pos
        self.item = dict(mesa.itens[pos])
        self.anot = [dict(a) for a in (self.item.get("anot") or [])]
        self.title(f"Anotar a página {pos + 1}")
        self.geometry(f"{esc(1200)}x{esc(860)}")
        self.transient(mesa.winfo_toplevel())
        self.var_ferr = tk.StringVar(value="texto")
        self.var_tam = tk.IntVar(value=16)
        self.cor_texto = "#000000"
        self.var_carimbo = tk.StringVar(value=self.CARIMBOS[0][0])
        self.cor_carimbo = self.CARIMBOS[0][1]
        self.var_img = tk.StringVar(value="")
        self.var_larg = tk.IntVar(value=22)
        self.sel, self._arr = None, None
        self.esc, self._W, self._H, self._foto = 1.0, 595.0, 842.0, None
        self._montar()
        self.after(120, self._ajustar_e_desenhar)

    # ── interface ────────────────────────────────────────────────────────────
    def _montar(self):
        esq = ttk.Frame(self, width=esc(300))
        esq.pack(side="left", fill="y", padx=8, pady=8)
        esq.pack_propagate(False)

        f = ttk.LabelFrame(esq, text=" Ferramenta ")
        f.pack(fill="x")
        for val, txt in (("texto", "✏  Texto"), ("carimbo", "🏷  Carimbo"), ("imagem", "🖋  Imagem / assinatura"),
                         ("mover", "✋  Mover / apagar")):
            ttk.Radiobutton(f, text=txt, value=val, variable=self.var_ferr).pack(anchor="w", padx=8, pady=1)

        ft = ttk.LabelFrame(esq, text=" Texto ")
        ft.pack(fill="x", pady=(6, 0))
        self.txt = tk.Text(ft, height=3, width=28, font=("Segoe UI", 10))
        self.txt.pack(fill="x", padx=8, pady=(6, 2))
        self.txt.insert("1.0", "Texto aqui")
        fl = ttk.Frame(ft)
        fl.pack(fill="x", padx=8, pady=(0, 6))
        ttk.Label(fl, text="Tamanho:").pack(side="left")
        ttk.Spinbox(fl, from_=6, to=96, textvariable=self.var_tam, width=4).pack(side="left", padx=4)
        self.btn_cor = tk.Button(fl, text="  cor  ", bg=self.cor_texto, fg="#ffffff", relief="flat", command=self._escolher_cor_texto)
        self.btn_cor.pack(side="left", padx=6)

        fc = ttk.LabelFrame(esq, text=" Carimbo ")
        fc.pack(fill="x", pady=(6, 0))
        cb = ttk.Combobox(fc, textvariable=self.var_carimbo, values=[c for c, _k in self.CARIMBOS], width=26)
        cb.pack(fill="x", padx=8, pady=(6, 2))
        cb.bind("<<ComboboxSelected>>", self._escolheu_carimbo)
        ttk.Label(fc, text="{DATA} vira a data de hoje. Pode digitar o seu.", style="Suave.TLabel").pack(anchor="w", padx=8)
        self.btn_cor_c = tk.Button(fc, text="  cor do carimbo  ", bg=self.cor_carimbo, fg="#ffffff", relief="flat",
                                   command=self._escolher_cor_carimbo)
        self.btn_cor_c.pack(anchor="w", padx=8, pady=(2, 6))

        fi = ttk.LabelFrame(esq, text=" Imagem / assinatura ")
        fi.pack(fill="x", pady=(6, 0))
        ttk.Button(fi, text="📁 Escolher imagem (PNG/JPG)…", command=self._escolher_imagem).pack(fill="x", padx=8, pady=(6, 2))
        self.lbl_img = ttk.Label(fi, text="(nenhuma)", style="Suave.TLabel", wraplength=esc(260))
        self.lbl_img.pack(anchor="w", padx=8)
        fw = ttk.Frame(fi)
        fw.pack(fill="x", padx=8, pady=(2, 6))
        ttk.Label(fw, text="Largura:").pack(side="left")
        ttk.Spinbox(fw, from_=3, to=100, textvariable=self.var_larg, width=4).pack(side="left", padx=4)
        ttk.Label(fw, text="% da página").pack(side="left")

        fa = ttk.LabelFrame(esq, text=" Nesta página ")
        fa.pack(fill="both", expand=True, pady=(6, 0))
        self.lista = tk.Listbox(fa, height=6, exportselection=False)
        self.lista.pack(fill="both", expand=True, padx=8, pady=(6, 2))
        self.lista.bind("<<ListboxSelect>>", self._escolheu_na_lista)
        bl = ttk.Frame(fa)
        bl.pack(fill="x", padx=8, pady=(0, 6))
        ttk.Button(bl, text="🗑 Apagar", command=self._apagar_selecionada).pack(side="left")
        ttk.Button(bl, text="Limpar tudo", command=self._limpar).pack(side="left", padx=4)

        bt = ttk.Frame(esq)
        bt.pack(fill="x", pady=(6, 0))
        ttk.Button(bt, text="✔ Concluir", command=self._concluir).pack(side="right")
        ttk.Button(bt, text="Cancelar", command=self.destroy).pack(side="right", padx=6)
        ttk.Button(esq, text="Aplicar também às outras páginas selecionadas na mesa", command=self._aplicar_nas_selecionadas
                   ).pack(fill="x", pady=(6, 0))

        dir_ = ttk.Frame(self)
        dir_.pack(side="left", fill="both", expand=True, pady=8, padx=(0, 8))
        topo = ttk.Frame(dir_)
        topo.pack(fill="x")
        ttk.Button(topo, text="−", width=3, command=lambda: self._zoom(1 / 1.2)).pack(side="left")
        ttk.Button(topo, text="+", width=3, command=lambda: self._zoom(1.2)).pack(side="left", padx=2)
        ttk.Button(topo, text="Ajustar", command=self._ajustar_e_desenhar).pack(side="left", padx=4)
        self.lbl_dica = ttk.Label(topo, style="Suave.TLabel",
                                  text="Clique na página para colocar · Mover/apagar: arraste ou botão direito apaga · Delete apaga a selecionada")
        self.lbl_dica.pack(side="left", padx=10)
        corpo = ttk.Frame(dir_)
        corpo.pack(fill="both", expand=True)
        self.cv = tk.Canvas(corpo, bg=_c("visor", "#4b5563"), highlightthickness=0)
        vsb = ttk.Scrollbar(corpo, orient="vertical", command=self.cv.yview)
        hsb = ttk.Scrollbar(dir_, orient="horizontal", command=self.cv.xview)
        self.cv.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        hsb.pack(side="bottom", fill="x")
        vsb.pack(side="right", fill="y")
        self.cv.pack(side="left", fill="both", expand=True)
        self.cv.bind("<ButtonPress-1>", self._clique)
        self.cv.bind("<B1-Motion>", self._arrastar)
        self.cv.bind("<ButtonRelease-1>", self._soltar)
        self.cv.bind("<Button-3>", self._botao_direito)
        self.cv.bind("<MouseWheel>", lambda e: (self._zoom(1.1 if e.delta > 0 else 1 / 1.1) if (e.state & 0x4)
                                                else self.cv.yview_scroll(passos_roda(e), "units")))
        self.bind("<Delete>", lambda e: self._apagar_selecionada() if self.focus_get() is not self.txt else None)

    # ── escolhas ─────────────────────────────────────────────────────────────
    def _escolher_cor_texto(self):
        from tkinter import colorchooser
        c = colorchooser.askcolor(color=self.cor_texto, parent=self)[1]
        if c:
            self.cor_texto = c
            self.btn_cor.config(bg=c)

    def _escolher_cor_carimbo(self):
        from tkinter import colorchooser
        c = colorchooser.askcolor(color=self.cor_carimbo, parent=self)[1]
        if c:
            self.cor_carimbo = c
            self.btn_cor_c.config(bg=c)

    def _escolheu_carimbo(self, _e=None):
        for nome, cor in self.CARIMBOS:
            if nome == self.var_carimbo.get():
                self.cor_carimbo = cor
                self.btn_cor_c.config(bg=cor)

    def _escolher_imagem(self):
        arq = filedialog.askopenfilename(parent=self, title="Imagem ou assinatura",
                                         filetypes=[("Imagens", "*.png *.jpg *.jpeg"), ("Todos", "*.*")])
        if arq:
            self.var_img.set(arq)
            self.lbl_img.config(text=os.path.basename(arq))
            self.var_ferr.set("imagem")

    # ── desenho ──────────────────────────────────────────────────────────────
    def _item_com_anot(self):
        it = dict(self.item)
        it["anot"] = [dict(a) for a in self.anot]
        return it

    def _ajustar_e_desenhar(self):
        d = montar_doc([self._item_com_anot()], {self.item["f"]: self.mesa._doc(self.item["f"])} if not self.item.get("branca") else {})
        try:
            self._W, self._H = d[0].rect.width, d[0].rect.height
        finally:
            d.close()
        largura = max(300, self.cv.winfo_width() - 2 * self.OX - 20)
        altura = max(300, self.cv.winfo_height() - 2 * self.OY)
        self.esc = max(0.3, min(largura / self._W, altura / self._H, 3.0))
        self._renderizar()

    def _zoom(self, f):
        self.esc = max(0.3, min(5.0, self.esc * f))
        self._renderizar()

    def _renderizar(self):
        it = self._item_com_anot()
        d = montar_doc([it], {it["f"]: self.mesa._doc(it["f"])} if not it.get("branca") else {})
        try:
            pg = d[0]
            self._W, self._H = pg.rect.width, pg.rect.height
            pix = pg.get_pixmap(matrix=fitz.Matrix(self.esc, self.esc))
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        finally:
            d.close()
        self._foto = ImageTk.PhotoImage(img)
        self.cv.delete("all")
        self.cv.create_rectangle(self.OX + 3, self.OY + 3, self.OX + img.width + 3, self.OY + img.height + 3, fill=_c("sombra", "#374151"), outline="")
        self.cv.create_image(self.OX, self.OY, image=self._foto, anchor="nw")
        self.cv.configure(scrollregion=(0, 0, img.width + 2 * self.OX + 10, img.height + 2 * self.OY + 10))
        self._desenhar_selecao()
        self._atualizar_lista()

    def _caixa_canvas(self, a):
        x0, y0, x1, y1 = metricas_anot(a, self._W, self._H)
        return (self.OX + x0 * self.esc, self.OY + y0 * self.esc, self.OX + x1 * self.esc, self.OY + y1 * self.esc)

    def _desenhar_selecao(self):
        self.cv.delete("sel")
        if self.sel is not None and 0 <= self.sel < len(self.anot):
            x0, y0, x1, y1 = self._caixa_canvas(self.anot[self.sel])
            self.cv.create_rectangle(x0 - 3, y0 - 3, x1 + 3, y1 + 3, outline=_c("selecao_borda", "#2563eb"), dash=(4, 3), width=2, tags="sel")

    def _atualizar_lista(self):
        self.lista.delete(0, "end")
        for a in self.anot:
            t = a.get("t")
            if t == "imagem":
                rot = "🖋 " + os.path.basename(a.get("arq", ""))
            else:
                rot = ("🏷 " if t == "carimbo" else "✏ ") + a.get("txt", "").replace("\n", " ")[:28]
            self.lista.insert("end", rot)
        if self.sel is not None and 0 <= self.sel < len(self.anot):
            self.lista.selection_set(self.sel)

    def _escolheu_na_lista(self, _e=None):
        s = self.lista.curselection()
        self.sel = s[0] if s else None
        self._desenhar_selecao()

    # ── interação ────────────────────────────────────────────────────────────
    def _normalizado(self, ev):
        x = (self.cv.canvasx(ev.x) - self.OX) / (self._W * self.esc)
        y = (self.cv.canvasy(ev.y) - self.OY) / (self._H * self.esc)
        return x, y

    def _achar(self, nx, ny):
        px, py = nx * self._W, ny * self._H
        for i in range(len(self.anot) - 1, -1, -1):
            x0, y0, x1, y1 = metricas_anot(self.anot[i], self._W, self._H)
            if x0 - 4 <= px <= x1 + 4 and y0 - 4 <= py <= y1 + 4:
                return i
        return None

    def _nova(self, ferr, nx, ny):
        if ferr == "texto":
            txt = self.txt.get("1.0", "end").strip("\n")
            if not txt.strip():
                messagebox.showinfo("Anotar", "Digite o texto na caixa “Texto”.", parent=self)
                return None
            a = {"t": "texto", "x": nx, "y": ny, "txt": txt, "tam": int(self.var_tam.get() or 16), "cor": self.cor_texto}
        elif ferr == "carimbo":
            txt = self.var_carimbo.get().strip().replace("{DATA}", datetime.date.today().strftime("%d/%m/%Y"))
            if not txt:
                return None
            a = {"t": "carimbo", "x": nx, "y": ny, "txt": txt, "tam": int(self.var_tam.get() or 16) + 6, "cor": self.cor_carimbo}
        else:
            arq = self.var_img.get()
            if not arq or not os.path.isfile(arq):
                messagebox.showinfo("Anotar", "Escolha primeiro a imagem (botão “Escolher imagem…”).", parent=self)
                return None
            try:
                with Image.open(arq) as im:
                    asp = im.height / max(1, im.width)
            except Exception as e:
                messagebox.showerror("Anotar", f"Não consegui abrir a imagem:\n{e}", parent=self)
                return None
            a = {"t": "imagem", "x": nx, "y": ny, "w": max(0.03, int(self.var_larg.get() or 22) / 100.0), "asp": asp, "arq": arq}
        x0, y0, x1, y1 = metricas_anot(a, self._W, self._H)          # o clique fica no CENTRO do que foi colocado
        a["x"] = max(0.0, min(1.0 - (x1 - x0) / self._W, nx - (x1 - x0) / (2 * self._W)))
        a["y"] = max(0.0, min(1.0 - (y1 - y0) / self._H, ny - (y1 - y0) / (2 * self._H)))
        return a

    def _clique(self, ev):
        nx, ny = self._normalizado(ev)
        if not (0 <= nx <= 1 and 0 <= ny <= 1):
            return
        ferr = self.var_ferr.get()
        if ferr == "mover":
            i = self._achar(nx, ny)
            self.sel = i
            self._arr = (nx - self.anot[i]["x"], ny - self.anot[i]["y"]) if i is not None else None
            self._desenhar_selecao()
            if i is not None:
                self.lista.selection_clear(0, "end")
                self.lista.selection_set(i)
            return
        a = self._nova(ferr, nx, ny)
        if a:
            self.anot.append(a)
            self.sel = len(self.anot) - 1
            self._renderizar()

    def _arrastar(self, ev):
        if self.var_ferr.get() != "mover" or self.sel is None or self._arr is None:
            return
        nx, ny = self._normalizado(ev)
        a = self.anot[self.sel]
        x0, y0, x1, y1 = metricas_anot(a, self._W, self._H)
        a["x"] = max(0.0, min(1.0 - (x1 - x0) / self._W, nx - self._arr[0]))
        a["y"] = max(0.0, min(1.0 - (y1 - y0) / self._H, ny - self._arr[1]))
        self._desenhar_selecao()

    def _soltar(self, _ev):
        if self.var_ferr.get() == "mover" and self._arr is not None:
            self._arr = None
            self._renderizar()

    def _botao_direito(self, ev):
        nx, ny = self._normalizado(ev)
        i = self._achar(nx, ny)
        if i is not None:
            del self.anot[i]
            self.sel = None
            self._renderizar()

    def _apagar_selecionada(self):
        if self.sel is not None and 0 <= self.sel < len(self.anot):
            del self.anot[self.sel]
            self.sel = None
            self._renderizar()

    def _limpar(self):
        if self.anot and messagebox.askyesno("Anotar", "Apagar TODAS as anotações desta página?", parent=self):
            self.anot, self.sel = [], None
            self._renderizar()

    # ── concluir ─────────────────────────────────────────────────────────────
    def _concluir(self):
        self.mesa._aplicar_anotacoes([self.pos], self.anot)
        self.destroy()

    def _aplicar_nas_selecionadas(self):
        alvos = sorted(self.mesa.sel | {self.pos})
        if not self.anot:
            messagebox.showinfo("Anotar", "Ainda não há anotações para copiar.", parent=self)
            return
        if len(alvos) < 2:
            messagebox.showinfo("Anotar", "Selecione na mesa as outras páginas (Ctrl+clique) antes de abrir esta janela.", parent=self)
            return
        if messagebox.askyesno("Anotar", f"Copiar estas {len(self.anot)} anotação(ões) para {len(alvos)} página(s) "
                                         "(substitui as que elas já tiverem)?", parent=self):
            self.mesa._aplicar_anotacoes(alvos, self.anot)
            self.destroy()


class _Dica:
    """Dica simples ao passar o mouse."""

    def __init__(self, widget, texto):
        self.w, self.t, self.j = widget, texto, None
        widget.bind("<Enter>", self._mostrar, add="+")
        widget.bind("<Leave>", self._esconder, add="+")

    def _mostrar(self, _e=None):
        if self.j:
            return
        self.j = tk.Toplevel(self.w)
        self.j.wm_overrideredirect(True)
        self.j.wm_geometry(f"+{self.w.winfo_rootx() + 12}+{self.w.winfo_rooty() + self.w.winfo_height() + 4}")
        tk.Label(self.j, text=self.t, justify="left", bg=_c("tip_bg", "#111827"), fg=_c("tip_fg", "#f9fafb"), padx=8, pady=5,
                 font=(FONTE, 9)).pack()

    def _esconder(self, _e=None):
        if self.j:
            self.j.destroy()
            self.j = None


def _achar_tesseract():
    """Caminho do tesseract.exe se existir neste PC (o OCR é opcional: serve só para sugerir 'linhas' em páginas escaneadas)."""
    try:
        import pytesseract
    except Exception:
        return None
    import shutil
    cand = []
    try:
        import cpdf_caminhos
        cand.append(cpdf_caminhos.get("tesseract"))
    except Exception:
        pass
    aqui = os.path.dirname(os.path.abspath(__file__))
    cand += [os.path.join(aqui, "tesseract", "tesseract.exe"),                   # o que acompanha o instalador
             os.path.join(aqui, "Tesseract-OCR", "tesseract.exe"),
             r"C:\Program Files\Tesseract-OCR\tesseract.exe", r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
             os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Tesseract-OCR", "tesseract.exe"),
             os.path.join(os.path.expanduser("~"), "Tesseract-OCR", "tesseract.exe"), shutil.which("tesseract")]
    for c in cand:
        if c and os.path.isfile(c):
            try:
                import cpdf_caminhos
                return cpdf_caminhos.caminho_seguro(c)      # acento no nome do usuário quebra o Tesseract: forma curta do caminho
            except Exception:
                return c
    return None


class JanelaEditar(tk.Toplevel):
    """EDITAR PÁGINA em tela cheia (serve para escaneados e digitais): selecione uma região (arrastando, ou duplo
    clique numa linha de texto) e OMITA, MOVA (arraste a região; Ctrl = copiar), TROQUE O TEXTO ou RECORTE a página.
    O PDF original nunca é alterado."""
    OX, OY = 14, 14

    def __init__(self, mesa, pos):
        super().__init__(mesa.winfo_toplevel())
        self.mesa, self.pos = mesa, pos
        self.item = dict(mesa.itens[pos])
        self.edic = [dict(e) for e in (self.item.get("edic") or [])]
        self.recorte = list(self.item["recorte"]) if self.item.get("recorte") else None
        self._inicial = (repr(self.edic), repr(self.recorte))
        self._pilha, self._refaz = [], []
        self.title(f"Editar a página {pos + 1}")
        self.transient(mesa.winfo_toplevel())
        self.geometry(f"{esc(1300)}x{esc(860)}")
        try:
            self.state("zoomed")
        except Exception:
            pass
        self.var_fundo = tk.StringVar(value="auto")
        self.cor_fundo = "#ffffff"
        self.esc, self._W, self._H, self._foto, self._img = 1.0, 595.0, 842.0, None, None
        self.sel, self.sel_texto = None, ""
        self._arr = None
        self.linhas = []                              # [(x0,y0,x1,y1,texto)] em pontos (página como é vista)
        self.tess = _achar_tesseract()
        self._montar()
        self.after(150, self._ajustar)

    # ── interface ────────────────────────────────────────────────────────────
    def _montar(self):
        esq = ttk.Frame(self, width=esc(310))
        esq.pack(side="left", fill="y", padx=8, pady=8)
        esq.pack_propagate(False)
        ttk.Label(esq, style="Suave.TLabel", wraplength=esc(290), justify="left",
                  text="1) ARRASTE no papel para marcar uma região (ou dê duplo clique numa linha de texto).\n"
                       "2) Escolha a ação abaixo. Para MOVER: arraste a região marcada (Ctrl = copiar).").pack(anchor="w")
        f = ttk.LabelFrame(esq, text=" Ações na região marcada ")
        f.pack(fill="x", pady=(8, 0))
        for txt, cmd in (("🗑  Omitir (apagar)   [Delete]", self.omitir), ("📝  Trocar o texto…", self.trocar_texto),
                         ("✂  Recortar a página nesta região", self.recortar), ("⬜  Remover o recorte da página", self.tirar_recorte)):
            ttk.Button(f, text=txt, command=cmd).pack(fill="x", padx=8, pady=2)
        ttk.Label(f, text="Ao apagar/mover, o buraco fica com:", style="Suave.TLabel").pack(anchor="w", padx=8, pady=(6, 0))
        for v, t in (("auto", "a cor do papel ao redor (recomendado)"), ("#ffffff", "branco"), ("cor", "escolher cor…")):
            ttk.Radiobutton(f, text=t, value=v, variable=self.var_fundo, command=self._escolheu_fundo).pack(anchor="w", padx=14)
        ttk.Label(f, text="").pack()

        g = ttk.LabelFrame(esq, text=" Desfazer ")
        g.pack(fill="x", pady=(8, 0))
        lin = ttk.Frame(g)
        lin.pack(fill="x", padx=8, pady=6)
        ttk.Button(lin, text="↶ Desfazer", command=self.desfazer).pack(side="left")
        ttk.Button(lin, text="↷ Refazer", command=self.refazer).pack(side="left", padx=4)
        ttk.Button(lin, text="Tirar tudo", command=self.restaurar).pack(side="left")

        if self.tess:
            h = ttk.LabelFrame(esq, text=" Páginas escaneadas ")
            h.pack(fill="x", pady=(8, 0))
            ttk.Button(h, text="🔎 Detectar linhas de texto (OCR)", command=self.detectar_ocr).pack(fill="x", padx=8, pady=6)
            ttk.Label(h, text="Depois, duplo clique numa linha a marca por inteiro.", style="Suave.TLabel",
                      wraplength=esc(280)).pack(anchor="w", padx=8, pady=(0, 6))
        self.lbl_info = ttk.Label(esq, text="", style="Suave.TLabel", wraplength=esc(290), justify="left")
        self.lbl_info.pack(anchor="w", pady=(8, 0))
        if self.item.get("anot"):
            ttk.Label(esq, style="Suave.TLabel", wraplength=esc(290), foreground=_c("aviso", "#b45309"),
                      text="As anotações (✍) desta página não aparecem aqui, mas continuam valendo.").pack(anchor="w", pady=(4, 0))

        bt = ttk.Frame(esq)
        bt.pack(side="bottom", fill="x", pady=(8, 0))
        ttk.Button(bt, text="✔ Concluir", command=self._concluir).pack(side="right")
        ttk.Button(bt, text="Cancelar", command=self._cancelar).pack(side="right", padx=6)

        dir_ = ttk.Frame(self)
        dir_.pack(side="left", fill="both", expand=True, pady=8, padx=(0, 8))
        topo = ttk.Frame(dir_)
        topo.pack(fill="x")
        ttk.Button(topo, text="−", width=3, command=lambda: self._zoom(1 / 1.2)).pack(side="left")
        ttk.Button(topo, text="+", width=3, command=lambda: self._zoom(1.2)).pack(side="left", padx=2)
        ttk.Button(topo, text="Ajustar", command=self._ajustar).pack(side="left", padx=4)
        ttk.Label(topo, style="Suave.TLabel", text="Ctrl+roda = zoom   ·   Ctrl+Z desfaz   ·   Esc tira a marcação   ·   "
                                                   "botão direito = menu").pack(side="left", padx=10)
        corpo = ttk.Frame(dir_)
        corpo.pack(fill="both", expand=True)
        self.cv = tk.Canvas(corpo, bg=_c("visor", "#4b5563"), highlightthickness=0, cursor="crosshair")
        vsb = ttk.Scrollbar(corpo, orient="vertical", command=self.cv.yview)
        hsb = ttk.Scrollbar(dir_, orient="horizontal", command=self.cv.xview)
        self.cv.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        hsb.pack(side="bottom", fill="x")
        vsb.pack(side="right", fill="y")
        self.cv.pack(side="left", fill="both", expand=True)
        self.cv.bind("<ButtonPress-1>", self._clique)
        self.cv.bind("<B1-Motion>", self._arrastar)
        self.cv.bind("<ButtonRelease-1>", self._soltar)
        self.cv.bind("<Double-Button-1>", self._duplo)
        self.cv.bind("<Button-3>", self._menu)
        self.cv.bind("<Motion>", self._cursor)
        self.cv.bind("<MouseWheel>", lambda e: (self._zoom(1.1 if e.delta > 0 else 1 / 1.1) if (e.state & 0x4)
                                                else self.cv.yview_scroll(passos_roda(e), "units")))
        self.bind("<Delete>", lambda e: self.omitir())
        self.bind("<Escape>", lambda e: self._limpar_sel())
        self.bind("<Control-z>", lambda e: self.desfazer())
        self.bind("<Control-y>", lambda e: self.refazer())
        self.protocol("WM_DELETE_WINDOW", self._cancelar)

    # ── fundo ────────────────────────────────────────────────────────────────
    def _escolheu_fundo(self):
        if self.var_fundo.get() == "cor":
            from tkinter import colorchooser
            c = colorchooser.askcolor(color=self.cor_fundo, parent=self)[1]
            if c:
                self.cor_fundo = c
            else:
                self.var_fundo.set("auto")

    def _fundo(self):
        v = self.var_fundo.get()
        return self.cor_fundo if v == "cor" else v

    # ── desenho ──────────────────────────────────────────────────────────────
    def _item_base(self):
        it = dict(self.item)
        it.pop("auto", None)                              # numeração/carimbo/timbre da mesa não entram na edição da página
        it.pop("anot", None)
        it.pop("recorte", None)
        it["edic"] = [dict(e) for e in self.edic]
        return it

    def _docs(self):
        return {self.item["f"]: self.mesa._doc(self.item["f"])} if not self.item.get("branca") else {}

    def _ajustar(self):
        d = montar_doc([dict(self.item, edic=None, recorte=None, anot=None, auto=None)], self._docs())
        try:
            self._W, self._H = d[0].rect.width, d[0].rect.height
        finally:
            d.close()
        largura = max(300, self.cv.winfo_width() - 2 * self.OX - 20)
        altura = max(300, self.cv.winfo_height() - 2 * self.OY)
        self.esc = max(0.3, min(largura / self._W, altura / self._H, 3.0))
        self._renderizar()

    def _zoom(self, f):
        self.esc = max(0.3, min(5.0, self.esc * f))
        self._renderizar()

    def _renderizar(self):
        d = montar_doc([self._item_base()], self._docs())
        try:
            pg = d[0]
            self._W, self._H = pg.rect.width, pg.rect.height
            pix = pg.get_pixmap(matrix=fitz.Matrix(self.esc, self.esc))
            self._img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            self._linhas_digitais(pg)
        finally:
            d.close()
        self._foto = ImageTk.PhotoImage(self._img)
        self.cv.delete("all")
        w, h = self._img.size
        self.cv.create_rectangle(self.OX + 3, self.OY + 3, self.OX + w + 3, self.OY + h + 3, fill=_c("sombra", "#374151"), outline="")
        self.cv.create_image(self.OX, self.OY, image=self._foto, anchor="nw")
        self.cv.configure(scrollregion=(0, 0, w + 2 * self.OX + 10, h + 2 * self.OY + 10))
        self._desenhar_recorte()
        self._desenhar_sel()
        n = len(self.edic)
        self.lbl_info.config(text=f"{n} alteração(ões) nesta página" + ("  ·  com recorte" if self.recorte else "")
                                  + f"  ·  zoom {self.esc * 100:.0f}%")

    def _linhas_digitais(self, pg):
        """Se a página tem texto de verdade (PDF digital), as linhas já vêm do próprio PDF."""
        try:
            m = pg.rotation_matrix
            achadas = []
            for b in pg.get_text("dict")["blocks"]:
                for ln in b.get("lines", []):
                    t = "".join(s["text"] for s in ln["spans"]).strip()
                    if t:
                        r = fitz.Rect(ln["bbox"]) * m
                        achadas.append((r.x0, r.y0, r.x1, r.y1, t))
            if achadas:
                self.linhas = achadas
            elif getattr(self, "_linhas_ocr", False) is False:
                self.linhas = []
        except Exception:
            pass

    def _pt(self, ev):
        return (self.cv.canvasx(ev.x) - self.OX) / self.esc, (self.cv.canvasy(ev.y) - self.OY) / self.esc

    def _cv_caixa(self, r):
        return (self.OX + r[0] * self.esc, self.OY + r[1] * self.esc, self.OX + r[2] * self.esc, self.OY + r[3] * self.esc)

    def _desenhar_sel(self):
        self.cv.delete("sel")
        if self.sel:
            x0, y0, x1, y1 = self._cv_caixa(self.sel)
            self.cv.create_rectangle(x0, y0, x1, y1, outline=_c("selecao_borda", "#2563eb"), width=2, dash=(5, 3), tags="sel")

    def _desenhar_recorte(self):
        self.cv.delete("recorte")
        if not self.recorte:
            return
        x0, y0, x1, y1 = self._cv_caixa((self.recorte[0] * self._W, self.recorte[1] * self._H,
                                         self.recorte[2] * self._W, self.recorte[3] * self._H))
        X0, Y0, X1, Y1 = self.OX, self.OY, self.OX + self._W * self.esc, self.OY + self._H * self.esc
        for a in ((X0, Y0, X1, y0), (X0, y1, X1, Y1), (X0, y0, x0, y1), (x1, y0, X1, y1)):
            self.cv.create_rectangle(*a, fill="#111827", stipple="gray50", outline="", tags="recorte")
        self.cv.create_rectangle(x0, y0, x1, y1, outline="#dc2626", width=2, tags="recorte")

    def _limpar_sel(self):
        self.sel, self.sel_texto = None, ""
        self._desenhar_sel()

    # ── mouse ────────────────────────────────────────────────────────────────
    def _dentro(self, p):
        return bool(self.sel) and self.sel[0] <= p[0] <= self.sel[2] and self.sel[1] <= p[1] <= self.sel[3]

    def _cursor(self, ev):
        if self._arr is None:
            self.cv.config(cursor="fleur" if self._dentro(self._pt(ev)) else "crosshair")

    def _clique(self, ev):
        p = self._pt(ev)
        if self._dentro(p):
            self._arr = {"modo": "mover", "p0": p, "copiar": bool(ev.state & 0x4), "ghost": None}
        else:
            self._arr = {"modo": "marcar", "p0": p}
            self.sel, self.sel_texto = None, ""
            self._desenhar_sel()

    def _arrastar(self, ev):
        a = self._arr
        if not a:
            return
        p = self._pt(ev)
        if a["modo"] == "marcar":
            x0, y0 = a["p0"]
            self.sel = (max(0, min(x0, p[0])), max(0, min(y0, p[1])),
                        min(self._W, max(x0, p[0])), min(self._H, max(y0, p[1])))
            self._desenhar_sel()
        else:
            dx, dy = p[0] - a["p0"][0], p[1] - a["p0"][1]
            a["d"] = (dx, dy)
            self.cv.delete("ghost")
            s = self.sel
            box = tuple(int(v * self.esc) for v in s)
            if a["ghost"] is None and box[2] > box[0] and box[3] > box[1]:
                try:
                    a["ghost"] = ImageTk.PhotoImage(self._img.crop(box))
                except Exception:
                    a["ghost"] = False
            x0, y0, x1, y1 = self._cv_caixa((s[0] + dx, s[1] + dy, s[2] + dx, s[3] + dy))
            if a["ghost"]:
                self.cv.create_image(x0, y0, image=a["ghost"], anchor="nw", tags="ghost")
            self.cv.create_rectangle(x0, y0, x1, y1, outline="#16a34a" if a["copiar"] else "#f97316", width=2, tags="ghost")

    def _soltar(self, ev):
        a, self._arr = self._arr, None
        if not a:
            return
        if a["modo"] == "marcar":
            s = self.sel
            if s and ((s[2] - s[0]) * self.esc < 4 or (s[3] - s[1]) * self.esc < 4):
                self.sel = None
            self.sel_texto = ""
            self._desenhar_sel()
            return
        self.cv.delete("ghost")
        dx, dy = a.get("d", (0, 0))
        if abs(dx) * self.esc < 4 and abs(dy) * self.esc < 4:
            return
        s = self.sel
        self._empilhar()
        self.edic.append({"t": "copiar" if a["copiar"] else "mover", "r": self._rel(s), "dx": dx / self._W, "dy": dy / self._H,
                          "fundo": self._fundo()})
        self.sel = (s[0] + dx, s[1] + dy, s[2] + dx, s[3] + dy)
        self._renderizar()

    def _duplo(self, ev):
        p = self._pt(ev)
        melhor = None
        for l in self.linhas:
            if l[0] <= p[0] <= l[2] and l[1] <= p[1] <= l[3]:
                area = (l[2] - l[0]) * (l[3] - l[1])
                if melhor is None or area < melhor[0]:
                    melhor = (area, l)
        if melhor:
            l = melhor[1]
            self.sel, self.sel_texto = (l[0] - 1, l[1] - 1, l[2] + 1, l[3] + 1), l[4]
            self._arr = None
            self._desenhar_sel()
        elif not self.linhas:
            self.lbl_info.config(text="Não achei texto aqui: arraste para marcar a região" +
                                      (" (ou use “Detectar linhas de texto”)." if self.tess else "."))

    def _menu(self, ev):
        p = self._pt(ev)
        m = tk.Menu(self, tearoff=0)
        tem = bool(self.sel)
        est = "normal" if tem else "disabled"
        m.add_command(label="🗑 Omitir região", command=self.omitir, state=est)
        m.add_command(label="📝 Trocar o texto…", command=self.trocar_texto, state=est)
        m.add_command(label="✂ Recortar a página nesta região", command=self.recortar, state=est)
        if self.recorte:
            m.add_command(label="⬜ Remover o recorte", command=self.tirar_recorte)
        m.add_separator()
        m.add_command(label="Tirar a marcação", command=self._limpar_sel, state=est)
        m.add_command(label="↶ Desfazer", command=self.desfazer, state="normal" if self._pilha else "disabled")
        m.tk_popup(ev.x_root, ev.y_root)

    # ── ações ────────────────────────────────────────────────────────────────
    def _rel(self, s):
        return [max(0.0, s[0] / self._W), max(0.0, s[1] / self._H), min(1.0, s[2] / self._W), min(1.0, s[3] / self._H)]

    def _empilhar(self):
        self._pilha.append(([dict(e) for e in self.edic], list(self.recorte) if self.recorte else None))
        self._refaz.clear()

    def _exige_sel(self):
        if not self.sel:
            self.lbl_info.config(text="Primeiro marque uma região: arraste no papel ou dê duplo clique numa linha.")
            return False
        return True

    def omitir(self):
        if not self._exige_sel():
            return
        self._empilhar()
        self.edic.append({"t": "omitir", "r": self._rel(self.sel), "fundo": self._fundo()})
        self._limpar_sel()
        self._renderizar()

    def trocar_texto(self):
        if not self._exige_sel():
            return
        novo = simpledialog.askstring("Trocar o texto", "Texto novo para esta região:\n(a região antiga é apagada e o texto novo "
                                      "é escrito no lugar, em fonte Arial/Helvetica)", initialvalue=self.sel_texto, parent=self)
        if novo is None:
            return
        self._empilhar()
        self.edic.append({"t": "retexto", "r": self._rel(self.sel), "txt": novo, "fundo": self._fundo(), "cor": "#000000"})
        self._limpar_sel()
        self._renderizar()

    def recortar(self):
        if not self._exige_sel():
            return
        self._empilhar()
        self.recorte = self._rel(self.sel)
        self._limpar_sel()
        self._renderizar()

    def tirar_recorte(self):
        if self.recorte:
            self._empilhar()
            self.recorte = None
            self._renderizar()

    def desfazer(self):
        if not self._pilha:
            return
        self._refaz.append(([dict(e) for e in self.edic], list(self.recorte) if self.recorte else None))
        self.edic, self.recorte = self._pilha.pop()
        self._renderizar()

    def refazer(self):
        if not self._refaz:
            return
        self._pilha.append(([dict(e) for e in self.edic], list(self.recorte) if self.recorte else None))
        self.edic, self.recorte = self._refaz.pop()
        self._renderizar()

    def restaurar(self):
        if (self.edic or self.recorte) and messagebox.askyesno("Editar página", "Tirar TODAS as alterações desta página?", parent=self):
            self._empilhar()
            self.edic, self.recorte = [], None
            self._limpar_sel()
            self._renderizar()

    # ── OCR opcional (escaneados) ────────────────────────────────────────────
    def detectar_ocr(self):
        try:
            import pytesseract
            from pytesseract import Output
            pytesseract.pytesseract.tesseract_cmd = self.tess
        except Exception as e:
            messagebox.showinfo("OCR", f"OCR indisponível: {e}", parent=self)
            return
        self.config(cursor="watch")
        self.update_idletasks()
        d = montar_doc([dict(self._item_base(), edic=[])], self._docs())
        try:
            z = 2.0
            pix = d[0].get_pixmap(matrix=fitz.Matrix(z, z))
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        finally:
            d.close()
        try:
            try:
                dados = pytesseract.image_to_data(img, lang="por", output_type=Output.DICT)
            except Exception:
                dados = pytesseract.image_to_data(img, output_type=Output.DICT)
        except Exception as e:
            self.config(cursor="")
            messagebox.showerror("OCR", f"Não consegui ler o texto:\n{e}", parent=self)
            return
        self.config(cursor="")
        grupos = {}
        for i, t in enumerate(dados["text"]):
            t = (t or "").strip()
            if not t or float(dados["conf"][i]) < 0:
                continue
            k = (dados["block_num"][i], dados["par_num"][i], dados["line_num"][i])
            x, y, w, h = dados["left"][i], dados["top"][i], dados["width"][i], dados["height"][i]
            g = grupos.setdefault(k, [x, y, x + w, y + h, []])
            g[0], g[1], g[2], g[3] = min(g[0], x), min(g[1], y), max(g[2], x + w), max(g[3], y + h)
            g[4].append(t)
        self.linhas = [(g[0] / z, g[1] / z, g[2] / z, g[3] / z, " ".join(g[4])) for g in grupos.values()]
        self._linhas_ocr = True
        self.lbl_info.config(text=f"{len(self.linhas)} linha(s) de texto detectadas — dê duplo clique numa para marcá-la.")

    # ── fechar ───────────────────────────────────────────────────────────────
    def _mudou(self):
        return (repr(self.edic), repr(self.recorte)) != self._inicial

    def _concluir(self):
        if self._mudou():
            self.mesa._aplicar_edicao(self.pos, self.edic, self.recorte)
        self.destroy()

    def _cancelar(self):
        if self._mudou() and not messagebox.askyesno("Editar página", "Descartar as alterações feitas nesta janela?", parent=self):
            return
        self.destroy()
