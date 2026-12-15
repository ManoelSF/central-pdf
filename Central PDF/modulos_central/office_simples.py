# -*- coding: utf-8 -*-
"""Word (.docx) e planilhas (.xlsx/.xlsm/.xls/.csv) em PDF SEM precisar do Microsoft Office nem do LibreOffice.

É o "plano B" do conversor: quando o Office/LibreOffice não existe (ou falha) neste computador, o texto, as tabelas,
negrito/itálico/sublinhado, listas, alinhamento e imagens do documento são montados em HTML e desenhados pelo PyMuPDF
(Story). A aparência NÃO é idêntica à do Word (cabeçalho/rodapé, colunas e campos automáticos ficam de fora): serve para
não ficar sem o PDF. Só usa bibliotecas que o programa já instala (python-docx, pandas/openpyxl, PyMuPDF)."""
import os
import html as _html
import tempfile

import fitz

_CSS = """
body { font-family: sans-serif; font-size: 11pt; }
p { margin: 0 0 6pt 0; }
h1 { font-size: 18pt; margin: 10pt 0 6pt 0; } h2 { font-size: 15pt; margin: 9pt 0 5pt 0; }
h3 { font-size: 13pt; margin: 8pt 0 4pt 0; } h4, h5, h6 { font-size: 11pt; margin: 6pt 0 4pt 0; }
table { border-collapse: collapse; margin: 0 0 8pt 0; }
td, th { border: 0.6pt solid #777777; padding: 3pt; vertical-align: top; }
"""


def _esc(txt):
    return _html.escape(txt, quote=False)


def _gravar_pdf(html, destino, pasta_img, mediabox, margens):
    """Desenha o HTML em páginas do tamanho `mediabox` (com `margens` = esquerda, topo, direita, base)."""
    story = fitz.Story(html=html, user_css=_CSS, archive=fitz.Archive(pasta_img) if pasta_img else None)
    escritor = fitz.DocumentWriter(destino)
    l, t, r, b = margens
    area = fitz.Rect(mediabox.x0 + l, mediabox.y0 + t, mediabox.x1 - r, mediabox.y1 - b)
    mais, paginas = 1, 0
    while mais and paginas < 2000:
        dev = escritor.begin_page(mediabox)
        mais, _ = story.place(area)
        story.draw(dev)
        escritor.end_page()
        paginas += 1
    escritor.close()
    return paginas


# ── Word ─────────────────────────────────────────────────────────────────────
def _familia(nome):
    n = (nome or "").lower()
    if any(k in n for k in ("courier", "consolas", "mono")):
        return "monospace"
    if any(k in n for k in ("times", "georgia", "cambria", "garamond", "book", "palatino", "serif")) and "sans" not in n:
        return "serif"
    return "sans-serif" if n else ""


def _runs_html(par, doc, tmp, imagens):
    from docx.shared import Emu
    saida = []
    for run in par.runs:
        # imagens dentro do run
        for blip in run._r.xpath(".//a:blip"):
            rid = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
            try:
                parte = doc.part.related_parts[rid]
                ext = os.path.splitext(parte.partname)[1] or ".png"
                nome = f"img{len(imagens) + 1}{ext}"
                with open(os.path.join(tmp, nome), "wb") as f:
                    f.write(parte.blob)
                larg = ""
                ext_el = run._r.xpath(".//wp:extent")
                if ext_el:
                    larg = f' width="{min(Emu(int(ext_el[0].get("cx"))).pt, 480):.0f}"'
                imagens.append(nome)
                saida.append(f'<img src="{nome}"{larg}/>')
            except Exception:
                pass
        txt = run.text
        if not txt:
            continue
        h = _esc(txt).replace("\t", "&nbsp;&nbsp;&nbsp;&nbsp;").replace("\n", "<br/>")
        estilo = []
        f = run.font
        try:
            if f.size:
                estilo.append(f"font-size:{f.size.pt:.1f}pt")
            fam = _familia(f.name)
            if fam:
                estilo.append(f"font-family:{fam}")
            if f.color is not None and f.color.rgb is not None:
                estilo.append(f"color:#{f.color.rgb}")
        except Exception:
            pass
        if run.bold:
            h = f"<b>{h}</b>"
        if run.italic:
            h = f"<i>{h}</i>"
        if run.underline:
            h = f"<u>{h}</u>"
        if estilo:
            h = f'<span style="{";".join(estilo)}">{h}</span>'
        saida.append(h)
    return "".join(saida)


def _par_html(par, doc, tmp, imagens):
    corpo = _runs_html(par, doc, tmp, imagens)
    nome_estilo = (par.style.name if par.style is not None else "") or ""
    tag = "p"
    if nome_estilo.lower() == "title":
        tag = "h1"
    elif nome_estilo.lower().startswith(("heading", "título", "titulo")):
        digitos = "".join(c for c in nome_estilo if c.isdigit())
        tag = f"h{min(max(int(digitos or 1), 1), 6)}"
    estilo = []
    al = {1: "center", 2: "right", 3: "justify"}.get(int(par.alignment) if par.alignment is not None else 0)
    if al:
        estilo.append(f"text-align:{al}")
    try:
        pf = par.paragraph_format
        if pf.left_indent:
            estilo.append(f"margin-left:{pf.left_indent.pt:.0f}pt")
        if pf.first_line_indent:
            estilo.append(f"text-indent:{pf.first_line_indent.pt:.0f}pt")
        if pf.space_after is not None:
            estilo.append(f"margin-bottom:{pf.space_after.pt:.0f}pt")
        if pf.space_before:
            estilo.append(f"margin-top:{pf.space_before.pt:.0f}pt")
    except Exception:
        pass
    lista = ""
    try:
        num = par._p.pPr.numPr if par._p.pPr is not None else None
        if num is not None or "list" in nome_estilo.lower() or "lista" in nome_estilo.lower():
            nivel = int(num.ilvl.val) if (num is not None and num.ilvl is not None) else 0
            lista = "• "
            estilo.append(f"margin-left:{18 + 18 * nivel}pt")
    except Exception:
        pass
    if not corpo and not lista:
        return '<p style="margin:0">&nbsp;</p>'
    attr = f' style="{";".join(estilo)}"' if estilo else ""
    return f"<{tag}{attr}>{lista}{corpo}</{tag}>"


def _tabela_html(tab, doc, tmp, imagens):
    from docx.text.paragraph import Paragraph
    linhas = []
    for row in tab.rows:
        vistos, celulas = [], []
        for cell in row.cells:                            # células mescladas na horizontal repetem o mesmo objeto
            tc = cell._tc
            if vistos and vistos[-1][0] is tc:
                vistos[-1][1] += 1
            else:
                vistos.append([tc, 1, cell])
        for tc, span, cell in vistos:
            conteudo = "".join(_par_html(Paragraph(p, cell), doc, tmp, imagens) for p in tc.iterchildren(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p")) or "&nbsp;"
            celulas.append(f'<td colspan="{span}">{conteudo}</td>' if span > 1 else f"<td>{conteudo}</td>")
        linhas.append("<tr>" + "".join(celulas) + "</tr>")
    return '<table width="100%">' + "".join(linhas) + "</table>"


def docx_para_pdf(origem, destino):
    """Converte um .docx em PDF só com bibliotecas Python. Levanta exceção se não conseguir."""
    import docx
    from docx.text.paragraph import Paragraph
    from docx.table import Table
    doc = docx.Document(origem)
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with tempfile.TemporaryDirectory(prefix="docx_simples_") as tmp:
        imagens, partes = [], []
        for el in doc.element.body.iterchildren():
            if el.tag == ns + "p":
                partes.append(_par_html(Paragraph(el, doc), doc, tmp, imagens))
            elif el.tag == ns + "tbl":
                partes.append(_tabela_html(Table(el, doc), doc, tmp, imagens))
        if not partes:
            partes = ["<p>&nbsp;</p>"]
        sec = doc.sections[0]
        try:
            larg, alt = sec.page_width.pt, sec.page_height.pt
            margens = (sec.left_margin.pt, sec.top_margin.pt, sec.right_margin.pt, sec.bottom_margin.pt)
            if not (200 < larg < 2000 and 200 < alt < 2000):
                raise ValueError
        except Exception:
            larg, alt, margens = 595.0, 842.0, (70.0, 70.0, 70.0, 70.0)
        _gravar_pdf("<body>" + "".join(partes) + "</body>", destino, tmp, fitz.Rect(0, 0, larg, alt), margens)
    return destino


# ── Planilhas ────────────────────────────────────────────────────────────────
def planilha_para_pdf(origem, destino):
    """Converte .xlsx/.xlsm/.xls/.ods/.csv em PDF (uma tabela por aba, ajustada à largura da página)."""
    import pandas as pd
    ext = os.path.splitext(origem)[1].lower()
    if ext == ".csv":
        try:
            abas = {"": pd.read_csv(origem, sep=None, engine="python", dtype=str, encoding="utf-8-sig").fillna("")}
        except UnicodeDecodeError:
            abas = {"": pd.read_csv(origem, sep=None, engine="python", dtype=str, encoding="latin-1").fillna("")}
    else:
        abas = {n: d.fillna("") for n, d in pd.read_excel(origem, sheet_name=None, dtype=str, header=None).items()}
    partes, max_cols = [], 1
    for nome, df in abas.items():
        if df.empty:
            continue
        max_cols = max(max_cols, df.shape[1])
        if nome:
            partes.append(f"<h3>{_esc(str(nome))}</h3>")
        cab = ext == ".csv"
        linhas = []
        if cab:
            linhas.append("<tr>" + "".join(f"<th>{_esc(str(c))}</th>" for c in df.columns) + "</tr>")
        for _i, lin in df.iterrows():
            linhas.append("<tr>" + "".join(f"<td>{_esc(str(v))}</td>" for v in lin.tolist()) + "</tr>")
        tam = 9 if max_cols <= 8 else 7
        partes.append(f'<table width="100%" style="font-size:{tam}pt">' + "".join(linhas) + "</table>")
    if not partes:
        raise ValueError("a planilha está vazia")
    retrato = max_cols <= 6
    caixa = fitz.Rect(0, 0, 595, 842) if retrato else fitz.Rect(0, 0, 842, 595)
    _gravar_pdf("<body>" + "".join(partes) + "</body>", destino, None, caixa, (36, 36, 36, 36))
    return destino
