# -*- coding: utf-8 -*-
"""
blindar.py — "Blindar" um PDF: vira um PDF SÓ DE IMAGENS e é fechado contra alteração. Só a lógica (a tela fica em blindar_ui.py).

O que acontece com cada arquivo (sempre uma CÓPIA nova; o original nunca é alterado):
  1. cada página é desenhada como imagem (JPEG) na resolução escolhida; o PDF novo é montado do zero, só com essas imagens:
     não sobra texto para selecionar, fontes, camadas, campos de formulário, comentários, anexos, JavaScript, marcadores nem links;
  2. os metadados (autor, programa, datas, histórico XMP) são zerados;
  3. opcionalmente, uma marca d'água em mosaico é gravada NOS PIXELS (não dá para "apagar" como objeto);
  4. o arquivo é cifrado com AES-256 e TODAS as permissões de alteração ficam desligadas (editar, copiar, anotar, montar páginas,
     preencher formulário); imprimir só se a pessoa pedir; uma senha para abrir é opcional;
  5. antes de dizer "pronto" o programa reabre o resultado e CONFERE (sem texto, uma imagem por página, permissões desligadas).

Limite honesto: isto dificulta muito, mas não impede. As permissões do PDF dependem de o leitor obedecê-las, e quem tiver tempo pode
refazer o texto por OCR a partir das imagens.
"""
import hashlib
import io
import os
import secrets

import fitz
from PIL import Image, ImageDraw, ImageFont

NIVEIS = {                                  # rótulo → (dpi, qualidade JPEG)
    "Alta (300 dpi)": (300, 88),
    "Boa (200 dpi) — recomendada": (200, 85),
    "Leve (150 dpi)": (150, 75),
}
NIVEL_PADRAO = "Boa (200 dpi) — recomendada"
MAX_MEGAPIXELS = 48                          # páginas enormes (plantas, mapas) têm a resolução reduzida para não esgotar a memória
PERMISSOES_PROIBIDAS = fitz.PDF_PERM_MODIFY | fitz.PDF_PERM_COPY | fitz.PDF_PERM_ANNOTATE | fitz.PDF_PERM_FORM | fitz.PDF_PERM_ASSEMBLE


class ErroBlindar(Exception):
    """Erro que a pessoa entende (vai direto para a tela)."""


def senha_forte(tamanho=18):
    """Senha aleatória, sem letras que se confundem (0/O, 1/l/I)."""
    alfabeto = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789"
    return "".join(secrets.choice(alfabeto) for _ in range(tamanho))


def _fonte(tamanho):
    for nome in ("arialbd.ttf", "segoeuib.ttf", "arial.ttf", "DejaVuSans-Bold.ttf"):
        try:
            return ImageFont.truetype(nome, tamanho)
        except OSError:
            continue
    return ImageFont.load_default()


def _marca_dagua(img, texto):
    """Texto em mosaico, na diagonal, gravado nos pixels (cinza translúcido: aparece sobre claro e sobre escuro)."""
    larg, alt = img.size
    diag = int((larg ** 2 + alt ** 2) ** 0.5) + 4
    tam = max(14, int(min(larg, alt) * 0.045))
    fonte = _fonte(tam)
    camada = Image.new("L", (diag, diag), 0)
    d = ImageDraw.Draw(camada)
    x0, y0, x1, y1 = d.textbbox((0, 0), texto, font=fonte)
    passo_x, passo_y = (x1 - x0) + tam * 3, (y1 - y0) + tam * 5
    for linha, y in enumerate(range(-passo_y, diag + passo_y, passo_y)):
        for x in range(-passo_x + (passo_x // 2 if linha % 2 else 0), diag + passo_x, passo_x):
            d.text((x, y), texto, fill=255, font=fonte)
    camada = camada.rotate(32, resample=Image.BICUBIC)
    esq, topo = (diag - larg) // 2, (diag - alt) // 2
    mascara = camada.crop((esq, topo, esq + larg, topo + alt)).point(lambda v: int(v * 0.20))     # ~20% de opacidade
    cor = (110, 110, 110) if img.mode == "RGB" else 110
    img.paste(Image.new(img.mode, img.size, cor), (0, 0), mascara)
    return img


def _jpeg(pix, qualidade, marca):
    modo = "L" if pix.n == 1 else "RGB"
    img = Image.frombytes(modo, (pix.width, pix.height), pix.samples)
    if marca:
        img = _marca_dagua(img, marca)
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=qualidade, optimize=True)
    return buf.getvalue()


def _restrito_para_quem_nao_e_dono(doc, resultado_senha):
    """O PDF de origem proíbe imprimir/copiar e a pessoa NÃO tem a senha de dono? Então não vamos fazer a cópia por imagens."""
    perm = doc.permissions
    proibe = not (perm & fitz.PDF_PERM_PRINT) or not (perm & fitz.PDF_PERM_COPY)
    return proibe and resultado_senha not in (4, 6)


def blindar_pdf(origem, destino, dpi=200, qualidade=85, cinza=False, senha_dono="", senha_abrir="", permitir_imprimir=False,
                marca="", senha_original="", progresso=None, cancelado=None):
    """Grava em `destino` a cópia blindada de `origem`. Devolve um dicionário com o resumo:
       paginas, bytes_antes, bytes_depois, sha256, senha_dono (a usada), reduzidas (páginas com resolução menor), conferido (lista)."""
    progresso = progresso or (lambda i, n: None)
    cancelado = cancelado or (lambda: False)
    if senha_abrir and senha_abrir == senha_dono:
        raise ErroBlindar("a senha de edição precisa ser DIFERENTE da senha para abrir "
                          "(com a mesma, quem abre o PDF passa a ter todos os poderes).")
    dono = senha_dono or senha_forte()
    doc = fitz.open(origem)
    try:
        r = 0
        if doc.needs_pass:
            r = doc.authenticate(senha_original or "")
            if r == 0:
                raise ErroBlindar("o PDF original tem senha para abrir e a senha informada não confere.")
        elif senha_original:
            r = doc.authenticate(senha_original)
        if _restrito_para_quem_nao_e_dono(doc, r):
            raise ErroBlindar("o PDF original NÃO permite imprimir/copiar e é preciso a senha de edição dele para fazer esta cópia.")
        n = len(doc)
        if n == 0:
            raise ErroBlindar("o PDF não tem páginas.")
        saida = fitz.open()
        reduzidas = []
        for i, pg in enumerate(doc):
            if cancelado():
                raise ErroBlindar("cancelado.")
            ret = pg.rect
            zoom = dpi / 72.0
            mp = ret.width * zoom * ret.height * zoom / 1e6
            if mp > MAX_MEGAPIXELS:
                zoom *= (MAX_MEGAPIXELS / mp) ** 0.5
                reduzidas.append(i + 1)
            pix = pg.get_pixmap(matrix=fitz.Matrix(zoom, zoom), colorspace=fitz.csGRAY if cinza else fitz.csRGB, alpha=False)
            dados = _jpeg(pix, qualidade, marca)
            del pix
            nova = saida.new_page(width=ret.width, height=ret.height)
            nova.insert_image(nova.rect, stream=dados)
            progresso(i + 1, n)
        saida.set_metadata({})                                   # autor, título, programa, datas
        saida.set_toc([])
        try:
            saida.del_xml_metadata()
        except Exception:
            pass
        perm = (fitz.PDF_PERM_PRINT | fitz.PDF_PERM_PRINT_HQ) if permitir_imprimir else 0
        saida.save(destino, garbage=4, deflate=True, encryption=fitz.PDF_ENCRYPT_AES_256, user_pw=senha_abrir or "",
                   owner_pw=dono, permissions=perm)
        saida.close()
    except Exception:
        if os.path.exists(destino):
            try:
                os.remove(destino)
            except OSError:
                pass
        raise
    finally:
        doc.close()
    conferido = conferir(destino, n, senha_abrir)
    h = hashlib.sha256()
    with open(destino, "rb") as f:
        for bloco in iter(lambda: f.read(1 << 20), b""):
            h.update(bloco)
    return {"paginas": n, "bytes_antes": os.path.getsize(origem), "bytes_depois": os.path.getsize(destino), "sha256": h.hexdigest(),
            "senha_dono": dono, "reduzidas": reduzidas, "conferido": conferido}


def conferir(caminho, paginas_esperadas, senha_abrir=""):
    """Reabre o resultado e confere o que foi prometido. Se algo falhar, apaga o arquivo e avisa (nunca entrega um PDF furado)."""
    problemas, ok = [], []
    d = fitz.open(caminho)
    try:
        if d.needs_pass:
            if not d.authenticate(senha_abrir or ""):
                problemas.append("não consegui reabrir com a senha para abrir")
        if len(d) != paginas_esperadas:
            problemas.append(f"{len(d)} página(s) em vez de {paginas_esperadas}")
        com_texto = sum(1 for p in d if p.get_text().strip())
        (problemas if com_texto else ok).append(f"{com_texto} página(s) com texto" if com_texto else "nenhum texto para selecionar")
        irregulares = [p.number + 1 for p in d if len(p.get_images(full=True)) != 1 or p.get_fonts() or list(p.annots()) or list(p.widgets())
                       or p.get_links()]
        (problemas if irregulares else ok).append(f"páginas fora do padrão: {irregulares[:5]}" if irregulares
                                                  else "cada página é uma única imagem (sem fontes, campos, comentários nem links)")
        perm = d.permissions
        abertas = [nome for nome, bit in (("editar", fitz.PDF_PERM_MODIFY), ("copiar", fitz.PDF_PERM_COPY), ("anotar", fitz.PDF_PERM_ANNOTATE),
                                          ("preencher", fitz.PDF_PERM_FORM), ("montar páginas", fitz.PDF_PERM_ASSEMBLE)) if perm & bit]
        (problemas if abertas else ok).append("permissões ainda abertas: " + ", ".join(abertas) if abertas
                                              else "editar, copiar, anotar e montar páginas bloqueados")
        meta = {k: v for k, v in (d.metadata or {}).items() if k not in ("format", "encryption") and v}
        (problemas if meta else ok).append("metadados restantes: " + ", ".join(meta) if meta else "metadados vazios")
    finally:
        d.close()
    if problemas:
        try:
            os.remove(caminho)
        except OSError:
            pass
        raise ErroBlindar("a conferência do resultado falhou (" + "; ".join(problemas) + "); o arquivo não foi mantido.")
    return ok
