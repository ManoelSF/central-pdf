# -*- coding: utf-8 -*-
"""
pdf_lote.py — lógica (sem tela) das ferramentas da Fase 2 (digitalização em lote):
  • FOLHA SEPARADORA com QR code (gerar) e SEPARAR um PDF digitalizado onde houver essa folha;
  • LIMPAR DIGITALIZAÇÃO: remover páginas em branco e cortar bordas escuras do scanner;
  • TÍTULO DO PDF (cabeçalho / maior texto da 1ª página) para renomear arquivos digitais.
O QR usa as bibliotecas opcionais `segno` (gerar) e `opencv-python-headless` (ler); sem elas o resto continua funcionando.
"""
import io
import os
import re
import fitz

try:
    import numpy as np
except Exception:                                   # pragma: no cover
    np = None

PREFIXO_SEP = "CPDFSEP"


def qr_disponivel():
    """(pode_gerar, pode_ler)"""
    try:
        import segno  # noqa: F401
        gerar = True
    except Exception:
        gerar = False
    try:
        import cv2  # noqa: F401
        ler = np is not None
    except Exception:
        ler = False
    return gerar, ler


# ══════════════════════════════════════════════════════════════════════════════
#  Nome de arquivo seguro
# ══════════════════════════════════════════════════════════════════════════════
def nome_seguro(t: str, limite: int = 120) -> str:
    t = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", str(t or ""))
    t = re.sub(r"\s+", " ", t).strip(" .")
    return t[:limite].strip(" .")


def caminho_livre(caminho: str) -> str:
    base, ext = os.path.splitext(caminho)
    c, k = caminho, 2
    while os.path.exists(c):
        c = f"{base} ({k}){ext}"
        k += 1
    return c


# ══════════════════════════════════════════════════════════════════════════════
#  1) FOLHA SEPARADORA (QR) — gerar e reconhecer
# ══════════════════════════════════════════════════════════════════════════════
def montar_payload(nome: str = "", tipo: str = "") -> str:
    """Texto que vai dentro do QR: 'CPDFSEP|nome=Maria Souza|tipo=ATESTADO' (nome e tipo são opcionais)."""
    partes = [PREFIXO_SEP]
    if nome.strip():
        partes.append("nome=" + nome.strip().replace("|", " "))
    if tipo.strip():
        partes.append("tipo=" + tipo.strip().replace("|", " "))
    return "|".join(partes)


def ler_payload(texto: str):
    """→ {'nome':…, 'tipo':…} se o texto for de uma folha separadora; senão None."""
    if not texto or not texto.startswith(PREFIXO_SEP):
        return None
    d = {}
    for parte in texto.split("|")[1:]:
        if "=" in parte:
            k, v = parte.split("=", 1)
            d[k.strip().lower()] = v.strip()
    return d


def gerar_folha_separadora(caminho_saida: str, nome: str = "", tipo: str = "", copias: int = 1) -> str:
    """Grava um PDF A4 com `copias` folhas separadoras (QR grande no centro + instruções)."""
    import segno
    payload = montar_payload(nome, tipo)
    buf = io.BytesIO()
    segno.make(payload, error="m", micro=False).save(buf, kind="png", scale=14, border=3)
    png = buf.getvalue()
    doc = fitz.open()
    for _ in range(max(1, int(copias))):
        pg = doc.new_page(width=595, height=842)
        titulo = "FOLHA SEPARADORA"
        w = fitz.get_text_length(titulo, fontname="hebo", fontsize=26)
        pg.insert_text(fitz.Point((595 - w) / 2, 110), titulo, fontname="hebo", fontsize=26)
        lado = 300
        pg.insert_image(fitz.Rect((595 - lado) / 2, 190, (595 + lado) / 2, 190 + lado), stream=png)
        linhas = ["Coloque esta folha ANTES de cada documento na pilha a digitalizar.",
                  "O programa corta o PDF digitalizado em cada folha como esta e descarta a folha."]
        if nome.strip():
            linhas.append(f"Nome: {nome.strip()}")
        if tipo.strip():
            linhas.append(f"Tipo: {tipo.strip()}")
        y = 540
        for i, l in enumerate(linhas):
            txt = l.encode("latin-1", "replace").decode("latin-1")
            tam = 12 if i < 2 else 16
            w = fitz.get_text_length(txt, fontname="helv" if i < 2 else "hebo", fontsize=tam)
            pg.insert_text(fitz.Point(max(20, (595 - w) / 2), y), txt, fontname="helv" if i < 2 else "hebo", fontsize=tam)
            y += 26 if i >= 2 else 20
    doc.save(caminho_saida, deflate=True)
    doc.close()
    return caminho_saida


def _cinza(page, dpi):
    pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY)
    return np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width)


def payload_da_pagina(page):
    """Texto do QR da página (só o das folhas separadoras: começa por CPDFSEP) ou None."""
    import cv2
    det = cv2.QRCodeDetector()
    for dpi in (110, 200, 300):
        try:
            img = _cinza(page, dpi)
            texto, _pts, _ = det.detectAndDecode(img)
        except Exception:
            texto = ""
        if texto and texto.startswith(PREFIXO_SEP):
            return texto
    return None


def detectar_separadoras(doc, cancelado=None) -> dict:
    """{indice_da_pagina: dados_do_payload} das páginas que são folhas separadoras."""
    achadas = {}
    for i, page in enumerate(doc):
        if cancelado and cancelado():
            break
        t = payload_da_pagina(page)
        if t:
            achadas[i] = ler_payload(t) or {}
    return achadas


def separar_por_folha(caminho: str, pasta_saida: str, descartar: bool = True, log=print, cancelado=None) -> list:
    """Divide o PDF em cada folha separadora. Nome de cada parte: 'Nome - TIPO.pdf' quando o QR traz nome/tipo,
    senão '<arquivo>_doc001.pdf'. Devolve os arquivos gerados."""
    base = os.path.splitext(os.path.basename(caminho))[0]
    os.makedirs(pasta_saida, exist_ok=True)
    gerados = []
    with fitz.open(caminho) as doc:
        seps = detectar_separadoras(doc, cancelado)
        if not seps:
            raise ValueError("nenhuma folha separadora encontrada")
        segmentos, atual, meta = [], [], {}
        for i in range(len(doc)):
            if i in seps:
                if atual:
                    segmentos.append((meta, atual))
                atual, meta = [], seps[i]
                if not descartar:
                    atual.append(i)
            else:
                atual.append(i)
        if atual:
            segmentos.append((meta, atual))
        for k, (m, paginas) in enumerate(segmentos, 1):
            if not paginas:
                continue
            nome = nome_seguro(" - ".join(x for x in (m.get("nome", ""), m.get("tipo", "")) if x)) or f"{base}_doc{k:03d}"
            destino = caminho_livre(os.path.join(pasta_saida, nome + ".pdf"))
            novo = fitz.open()
            for p in paginas:
                novo.insert_pdf(doc, from_page=p, to_page=p)
            novo.save(destino, garbage=3, deflate=True)
            novo.close()
            gerados.append(destino)
            log(f"   ✓ {len(paginas)} pág. → {os.path.basename(destino)}")
    return gerados


# ══════════════════════════════════════════════════════════════════════════════
#  2) LIMPAR DIGITALIZAÇÃO
# ══════════════════════════════════════════════════════════════════════════════
def pagina_em_branco(page, margem=0.04, tolerancia=0.0015) -> bool:
    """Página sem texto digital e (quase) sem tinta, ignorando a margem onde costuma ter sombra/borda do scanner."""
    if len((page.get_text() or "").strip()) > 3:
        return False
    g = _cinza(page, 60)
    h, w = g.shape
    mh, mw = int(h * margem), int(w * margem)
    miolo = g[mh:h - mh, mw:w - mw]
    if miolo.size == 0:
        return True
    return float((miolo < 150).mean()) < tolerancia


def caixa_do_conteudo(page, dpi=100, margem_mm=4):
    """Retângulo (em coordenadas da página, sem rotação) que contém o conteúdo, sem as bordas escuras do scanner.
    None se não achar nada de útil ou se o corte for desprezível."""
    g = _cinza(page, dpi)
    h, w = g.shape
    escuro = g < 160
    linhas, colunas = escuro.mean(axis=1), escuro.mean(axis=0)          # fração de pixels escuros em cada linha/coluna
    t, b, l, r = 0, h - 1, 0, w - 1
    while t < b and linhas[t] > 0.9:                                     # borda do scanner = linha quase toda escura
        t += 1
    while b > t and linhas[b] > 0.9:
        b -= 1
    while l < r and colunas[l] > 0.9:
        l += 1
    while r > l and colunas[r] > 0.9:
        r -= 1
    t, b, l, r = t + 1, b - 1, l + 1, r - 1                              # +1 px: sobra da transição do contorno
    miolo = g[t:b + 1, l:r + 1]
    if miolo.size == 0:
        return None
    fundo = float(np.median(miolo))
    ys, xs = np.where(miolo < fundo - 45)
    if len(ys) < 20:
        return None
    y0, y1, x0, x1 = ys.min() + t, ys.max() + t, xs.min() + l, xs.max() + l
    m = int(margem_mm / 25.4 * dpi)
    y0, y1, x0, x1 = max(0, y0 - m), min(h - 1, y1 + m), max(0, x0 - m), min(w - 1, x1 + m)
    if (x1 - x0) * (y1 - y0) > 0.97 * w * h:
        return None                                              # quase a página toda: não vale cortar
    esc = 72.0 / dpi
    visivel = fitz.Rect(x0 * esc, y0 * esc, (x1 + 1) * esc, (y1 + 1) * esc)
    caixa = visivel * page.derotation_matrix
    caixa.normalize()
    return caixa & page.cropbox


def limpar_digitalizacao(doc, remover_brancas=True, cortar_bordas=True, so_imagens=True, log=lambda *_: None) -> dict:
    """Remove páginas em branco e corta as bordas escuras (cropbox: não apaga nada do arquivo).
    `so_imagens`: só corta páginas que são imagem digitalizada (páginas digitais não são mexidas)."""
    brancas, cortadas = [], 0
    for i, page in enumerate(doc):
        if remover_brancas and pagina_em_branco(page):
            brancas.append(i)
            continue
        if cortar_bordas:
            eh_scan = len((page.get_text() or "").strip()) < 20 or not so_imagens
            if page.get_images(full=True) and eh_scan or not so_imagens:
                cx = caixa_do_conteudo(page)
                if cx is not None and not cx.is_empty:
                    page.set_cropbox(cx)
                    cortadas += 1
    if brancas:
        if len(brancas) >= len(doc):
            brancas = []                                              # nunca apaga tudo
        else:
            doc.delete_pages(brancas)
    return {"brancas": [b + 1 for b in brancas], "cortadas": cortadas}


# ══════════════════════════════════════════════════════════════════════════════
#  3) TÍTULO DO PDF
# ══════════════════════════════════════════════════════════════════════════════
_TITULOS_RUINS = re.compile(r"^(untitled|sem t[ií]tulo|document\d*|documento\d*|microsoft (word|excel|powerpoint)\b.*|"
                            r".*\.(docx?|xlsx?|pptx?|pdf|txt|odt|tmp)|scan\w*|img[_-]?\d+|digitaliza\w*|.{0,3})$", re.I)


def titulo_do_pdf(doc, usar_metadados=True) -> str:
    """Melhor título do PDF: metadado 'Title' (se parecer de verdade) ou o MAIOR texto do alto da 1ª página (até 2 linhas)."""
    if usar_metadados:
        t = (doc.metadata or {}).get("title", "").strip()
        if t and not _TITULOS_RUINS.match(t):
            return nome_seguro(t)
    if not len(doc):
        return ""
    page = doc[0]
    try:
        blocos = page.get_text("dict")["blocks"]
    except Exception:
        return ""
    linhas = []
    for b in blocos:
        for ln in b.get("lines", []):
            txt = "".join(sp["text"] for sp in ln["spans"]).strip()
            if len(txt) >= 3 and ln["spans"]:
                tam = max(sp["size"] for sp in ln["spans"])
                linhas.append((ln["bbox"][1], tam, txt))
    if not linhas:
        return ""
    alto = page.rect.height * 0.55
    candidatas = [x for x in linhas if x[0] < alto] or linhas
    maior = max(x[1] for x in candidatas)
    escolhidas = sorted((x for x in candidatas if x[1] >= maior * 0.92), key=lambda x: x[0])[:2]
    titulo = " ".join(x[2] for x in escolhidas)
    return nome_seguro(titulo)
