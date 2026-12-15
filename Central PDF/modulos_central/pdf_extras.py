# -*- coding: utf-8 -*-
"""
pdf_extras.py — lógica (sem tela) das ferramentas da Fase 1:
  • numeração BATES (identificador único por página: PROC-000123);
  • JUNTAR com ÍNDICE clicável, MARCADORES e numeração "fls.";
  • HIGIENIZAR (tirar metadados, comentários, anexos, JavaScript… antes de enviar);
  • CARIMBO / MARCA D'ÁGUA de texto e PAPEL TIMBRADO (PDF por cima ou por trás).
Tudo trabalha em arquivos novos: o original nunca é alterado.
"""
import datetime
import os
import re
import fitz

POSICOES = ["Inferior direita", "Inferior centro", "Inferior esquerda",
            "Superior direita", "Superior centro", "Superior esquerda", "Centro"]
CORES = {"Preto": (0, 0, 0), "Vermelho": (0.75, 0, 0), "Azul": (0, 0.2, 0.75), "Cinza": (0.45, 0.45, 0.45)}


def texto_latin1(s) -> str:
    """A fonte padrão (Helvetica) só tem o alfabeto latino: troca o que não existir por '?'."""
    return str(s).encode("latin-1", "replace").decode("latin-1")


def _lista_paginas(total: int, paginas) -> set:
    """`paginas`: None/'' = todas; ou um conjunto de índices (0-based) já pronto."""
    if not paginas:
        return set(range(total))
    return {p for p in paginas if 0 <= p < total}


# ══════════════════════════════════════════════════════════════════════════════
#  Texto numa posição da página (como a pessoa VÊ a página, mesmo girada)
# ══════════════════════════════════════════════════════════════════════════════
def escrever_na_pagina(page, txt, pos="Inferior direita", tam=11, cor=(0, 0, 0), margem_mm=10, fundo=False,
                       opacidade=1.0, angulo=0, fonte="helv"):
    txt = texto_latin1(txt)
    larg = fitz.get_text_length(txt, fontname=fonte, fontsize=tam)
    visivel = fitz.Rect(page.rect)                                        # page.rect já é o retângulo COMO É VISTO (página girada incluída)
    margem = max(0, margem_mm) * 72 / 25.4
    if "esquerda" in pos:
        x = visivel.x0 + margem
    elif "direita" in pos:
        x = visivel.x1 - margem - larg
    else:
        x = (visivel.x0 + visivel.x1 - larg) / 2
    if pos.startswith("Inferior"):
        y = visivel.y1 - margem
    elif pos.startswith("Superior"):
        y = visivel.y0 + margem + tam
    else:
        y = (visivel.y0 + visivel.y1) / 2 + tam * 0.35
    if fundo and not angulo:
        caixa = fitz.Rect(x - 3, y - tam, x + larg + 3, y + tam * 0.3) * page.derotation_matrix
        caixa.normalize()
        page.draw_rect(caixa, color=None, fill=(1, 1, 1), overlay=True)
    ponto = fitz.Point(x, y) * page.derotation_matrix
    morph = None
    if angulo:
        centro = fitz.Point(x + larg / 2, y - tam * 0.35) * page.derotation_matrix
        morph = (centro, fitz.Matrix(angulo))
        ponto = fitz.Point(centro.x - larg / 2, centro.y + tam * 0.35)         # (só para a página sem rotação)
        if page.rotation:
            ponto = fitz.Point(x, y) * page.derotation_matrix
    page.insert_text(ponto, txt, fontsize=tam, fontname=fonte, color=cor, rotate=page.rotation,
                     fill_opacity=opacidade, morph=morph)


# ══════════════════════════════════════════════════════════════════════════════
#  1) BATES
# ══════════════════════════════════════════════════════════════════════════════
def texto_bates(n: int, prefixo: str = "", sufixo: str = "", digitos: int = 6) -> str:
    return f"{prefixo}{n:0{max(1, int(digitos))}d}{sufixo}"


def numerar_bates(doc, inicio=1, prefixo="", sufixo="", digitos=6, pos="Inferior direita", tam=10, cor=(0, 0, 0),
                  margem_mm=8, fundo=True, paginas=None) -> int:
    """Carimba o número Bates em cada página. Devolve o PRÓXIMO número livre (para continuar no arquivo seguinte)."""
    n = int(inicio)
    alvo = _lista_paginas(len(doc), paginas)
    for i, page in enumerate(doc):
        if i not in alvo:
            continue
        escrever_na_pagina(page, texto_bates(n, prefixo, sufixo, digitos), pos, tam, cor, margem_mm, fundo)
        n += 1
    return n


# ══════════════════════════════════════════════════════════════════════════════
#  2) JUNTAR com índice, marcadores e "fls."
# ══════════════════════════════════════════════════════════════════════════════
def titulo_do_arquivo(nome: str) -> str:
    """'03 - Contrato_social.pdf' -> 'Contrato social'  (tira a extensão, o número de ordem e os '_')."""
    t = os.path.splitext(os.path.basename(nome))[0]
    t = re.sub(r"^\s*\d+\s*[-_.)]+\s*", "", t)
    t = t.replace("_", " ").strip()
    return t or os.path.splitext(os.path.basename(nome))[0]


LINHAS_POR_PAGINA_INDICE = 36


def _pagina_indice(merger, pos, titulo, entradas, primeira_do_indice, total_indice):
    """Cria UMA página de índice na posição `pos` (0-based) com as `entradas` [(titulo, pagina_final_1based)]."""
    larg, alt = 595, 842
    page = merger.new_page(pno=pos, width=larg, height=alt)
    esq, dir_ = 60, larg - 60
    y = 70
    if primeira_do_indice:
        rotulo = texto_latin1(titulo)
        w = fitz.get_text_length(rotulo, fontname="hebo", fontsize=18)
        page.insert_text(fitz.Point((larg - w) / 2, y), rotulo, fontsize=18, fontname="hebo")
        y += 40
    tam = 11
    for texto, destino in entradas:
        rot = f"fls. {destino}"
        w_rot = fitz.get_text_length(rot, fontname="helv", fontsize=tam)
        disponivel = dir_ - esq - w_rot - 20
        t = texto_latin1(texto)
        while fitz.get_text_length(t, fontname="helv", fontsize=tam) > disponivel and len(t) > 4:
            t = t[:-2]
            if fitz.get_text_length(t + "…", fontname="helv", fontsize=tam) <= disponivel:
                t += "..."
                break
        w_t = fitz.get_text_length(t, fontname="helv", fontsize=tam)
        w_pt = fitz.get_text_length(".", fontname="helv", fontsize=tam)
        pontos = "." * max(2, int((dir_ - esq - w_t - w_rot - 12) / w_pt))
        page.insert_text(fitz.Point(esq, y), t, fontsize=tam, fontname="helv", color=(0, 0, 0.55))
        page.insert_text(fitz.Point(esq + w_t + 4, y), pontos, fontsize=tam, fontname="helv", color=(0.5, 0.5, 0.5))
        page.insert_text(fitz.Point(dir_ - w_rot, y), rot, fontsize=tam, fontname="helv")
        page.insert_link({"kind": fitz.LINK_GOTO, "from": fitz.Rect(esq, y - tam, dir_, y + 4),
                          "page": destino - 1, "to": fitz.Point(0, 0)})
        y += 20
    return page


def juntar_com_indice(caminhos, saida, indice=True, marcadores=True, numerar=True, titulo_indice="ÍNDICE",
                      prefixo_fls="fls. ", mostrar_total=True, log=lambda *_: None) -> dict:
    """Junta `caminhos` (na ordem dada) num PDF. Opções: página(s) de ÍNDICE clicável no início, MARCADORES (um por arquivo)
    e numeração 'fls. n/total' em todas as páginas (a página do índice conta como a fls. 1)."""
    merger = fitz.open()
    itens = []                                      # (título, página inicial 0-based, nº de páginas)
    for cam in caminhos:
        try:
            with fitz.open(cam) as d:
                ini = len(merger)
                merger.insert_pdf(d)
                itens.append((titulo_do_arquivo(cam), ini, len(merger) - ini))
        except Exception as e:
            log(f"   ⚠ não consegui abrir {os.path.basename(cam)}: {e}")
    if not itens:
        merger.close()
        raise ValueError("Nenhum PDF pôde ser lido.")
    k = 0
    if indice:
        k = -(-len(itens) // LINHAS_POR_PAGINA_INDICE)
        entradas = [(t, ini + k + 1) for t, ini, _n in itens]
        for p in range(k):
            lote = entradas[p * LINHAS_POR_PAGINA_INDICE:(p + 1) * LINHAS_POR_PAGINA_INDICE]
            _pagina_indice(merger, p, titulo_indice, lote, p == 0, k)
    if marcadores:
        toc = ([[1, titulo_indice.title() if indice else "", 1]] if indice else [])
        toc += [[1, t, ini + k + 1] for t, ini, _n in itens]
        merger.set_toc(toc)
    total = len(merger)
    if numerar:
        for i, page in enumerate(merger, 1):
            escrever_na_pagina(page, f"{prefixo_fls}{i}" + (f"/{total}" if mostrar_total else ""), "Inferior direita", 10,
                               (0, 0, 0), 8, True)
    merger.save(saida, garbage=3, deflate=True)
    merger.close()
    return {"paginas": total, "arquivos": len(itens), "paginas_indice": k}


# ══════════════════════════════════════════════════════════════════════════════
#  3) HIGIENIZAR
# ══════════════════════════════════════════════════════════════════════════════
def _tem_javascript(doc, limite=30000) -> bool:
    for xref in range(1, min(doc.xref_length(), limite)):
        try:
            s = doc.xref_object(xref, compressed=True)
        except Exception:
            continue
        if "/JavaScript" in s or "/JS " in s or "/JS(" in s or "/JS<" in s:
            return True
    return False


def inspecionar(doc) -> dict:
    """O que o PDF carrega além do conteúdo visível."""
    meta = {k: v for k, v in (doc.metadata or {}).items() if v and k not in ("format", "encryption")}
    comentarios = sum(len(list(p.annots() or [])) for p in doc)
    try:
        xml = bool((doc.get_xml_metadata() or "").strip())
    except Exception:
        xml = False
    return {"metadados": meta, "xml": xml, "comentarios": comentarios, "anexos": doc.embfile_count(),
            "javascript": _tem_javascript(doc), "marcadores": len(doc.get_toc() or []),
            "formulario": bool(getattr(doc, "is_form_pdf", False))}


def resumo_inspecao(info: dict) -> list:
    linhas = []
    if info["metadados"]:
        linhas.append("metadados: " + ", ".join(f"{k}" for k in info["metadados"]))
    if info["xml"]:
        linhas.append("metadados XMP (histórico de edição, programa usado…)")
    if info["comentarios"]:
        linhas.append(f"{info['comentarios']} comentário(s)/marcação(ões)")
    if info["anexos"]:
        linhas.append(f"{info['anexos']} arquivo(s) anexado(s) dentro do PDF")
    if info["javascript"]:
        linhas.append("JavaScript embutido")
    if info["marcadores"]:
        linhas.append(f"{info['marcadores']} marcador(es)")
    return linhas


def higienizar(caminho, saida, metadados=True, comentarios=True, anexos=True, javascript=True, marcadores=False,
               links=False, campos=False, ocultos=False) -> dict:
    """Grava em `saida` uma cópia sem o que foi marcado. NÃO mexe no texto das páginas (nem na camada de OCR, a menos que
    `ocultos` seja ligado). Devolve {'antes': inspeção, 'depois': inspeção}."""
    with fitz.open(caminho) as doc:
        antes = higienizar_doc(doc, metadados, comentarios, anexos, javascript, marcadores, links, campos, ocultos)
        doc.save(saida, garbage=4, deflate=True, clean=True)
    with fitz.open(saida) as d2:
        depois = inspecionar(d2)
    return {"antes": antes, "depois": depois}


def higienizar_doc(doc, metadados=True, comentarios=True, anexos=True, javascript=True, marcadores=False,
                   links=False, campos=False, ocultos=False) -> dict:
    """Mesma limpeza de `higienizar`, mas num documento já aberto (em memória); quem chama grava depois.
    Devolve a inspeção de ANTES (o que havia no documento)."""
    antes = inspecionar(doc)
    if comentarios:
        for page in doc:
            for a in list(page.annots() or []):
                page.delete_annot(a)
    doc.scrub(attached_files=anexos, embedded_files=anexos, javascript=javascript, metadata=metadados,
              xml_metadata=metadados, reset_responses=comentarios, remove_links=links, reset_fields=campos,
              hidden_text=ocultos, clean_pages=True, redactions=False, redact_images=0, thumbnails=True)
    if metadados:
        doc.set_metadata({})
        try:
            doc.del_xml_metadata()
        except Exception:
            pass
    if marcadores:
        doc.set_toc([])
    return antes


# ══════════════════════════════════════════════════════════════════════════════
#  4) CARIMBO / MARCA D'ÁGUA / PAPEL TIMBRADO
# ══════════════════════════════════════════════════════════════════════════════
def expandir_texto(modelo: str, arquivo="", pagina=1, total=1) -> str:
    """{data} {hora} {arquivo} {pagina} {total} dentro do texto do carimbo."""
    agora = datetime.datetime.now()
    return (modelo.replace("{data}", agora.strftime("%d/%m/%Y")).replace("{hora}", agora.strftime("%H:%M"))
            .replace("{arquivo}", os.path.splitext(os.path.basename(arquivo))[0]).replace("{pagina}", str(pagina))
            .replace("{total}", str(total)))


def aplicar_carimbo(doc, modelo, pos="Centro", tam=48, cor=(0.75, 0, 0), opacidade=0.3, angulo=0, margem_mm=10,
                    paginas=None, arquivo="") -> int:
    alvo = _lista_paginas(len(doc), paginas)
    for i, page in enumerate(doc):
        if i in alvo:
            escrever_na_pagina(page, expandir_texto(modelo, arquivo, i + 1, len(doc)), pos, tam, cor, margem_mm, False,
                               opacidade, angulo, fonte="hebo")
    return len(alvo)


def aplicar_timbre(doc, caminho_timbre, atras=True, paginas=None) -> int:
    """Coloca a 1ª página do PDF `caminho_timbre` em cada página (por trás ou por cima). Por trás só aparece onde a
    página é transparente; em páginas escaneadas (imagem cheia) use "por cima"."""
    alvo = _lista_paginas(len(doc), paginas)
    with fitz.open(caminho_timbre) as src:
        for i, page in enumerate(doc):
            if i in alvo:
                page.show_pdf_page(page.rect, src, 0, overlay=not atras)
    return len(alvo)
