# -*- coding: utf-8 -*-
"""
comparar_arquivos.py — compara duas versões de um documento em PDF, Word (.docx) ou Excel (.xlsx), em qualquer combinação.
Só a lógica (a tela está em analise_ui.AbaComparar). Os arquivos originais nunca são alterados.

  PDF × PDF      o mesmo motor de sempre (analise_pdf.comparar): marca de vermelho o que saiu e de verde o que entrou.
  Word × Word    parágrafos e linhas de tabela, depois palavra por palavra. Texto de alterações controladas (aceitas) conta como texto.
  Excel × Excel  planilha por planilha: alinha as linhas (uma linha inserida não vira "tudo mudou") e compara célula a célula,
                 fórmulas incluídas (mostra a fórmula e o valor calculado).
  Misturados     (ex.: a minuta em Word × o PDF assinado) compara o TEXTO palavra por palavra. Só o PDF recebe marca-texto.

Gera um relatório em PDF (sempre), o PDF marcado (quando há PDF) e, se há Excel, uma lista das diferenças em .xlsx.
"""
import datetime
import difflib
import html as _html
import os
import re
import shutil
import tempfile
import zipfile
from itertools import zip_longest

import fitz
from lxml import etree

from modulos_central import analise_pdf as A

EXTENSOES = {".pdf": "pdf", ".docx": "docx", ".xlsx": "xlsx", ".doc": "docx", ".xls": "xlsx"}      # .doc/.xls: o Office converte antes de comparar
ROTULO = {"pdf": "PDF", "docx": "Word", "xlsx": "Excel"}
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
LIMITE_LINHAS_ALINHAR = 60000          # planilhas maiores que isso são comparadas linha a linha, na mesma posição (rápido)


class ErroComparacao(Exception):
    """Erro que a pessoa entende (vai direto para a tela)."""


def tipo_de(caminho):
    return EXTENSOES.get(os.path.splitext(caminho)[1].lower())


def _verificar(caminho, rotulo):
    t = tipo_de(caminho)
    if t is None:
        ext = os.path.splitext(caminho)[1] or "sem extensão"
        raise ErroComparacao(f"o arquivo {rotulo} ({ext}) não é de um tipo que eu compare: use PDF, Word (.doc/.docx) ou Excel (.xls/.xlsx).")
    if not os.path.isfile(caminho):
        raise ErroComparacao(f"não achei o arquivo {rotulo}.")
    from modulos_central import protecao
    est = protecao.estado(caminho)              # (.doc/.xls: sem como saber daqui; se tiver senha, o Word/Excel recusa ao converter)
    if est["abrir"]:
        raise ErroComparacao(f"o arquivo {rotulo} pede senha para abrir: tire a senha em “Bloquear arquivos › Desbloquear” e compare a cópia.")
    return t


# ══════════════════════════════════════════════════════════════════════════════
#  Leitura: cada formato vira palavras com o lugar de onde vieram
#  palavra = (texto, local, rect)   rect só existe para PDF (serve para marcar)
# ══════════════════════════════════════════════════════════════════════════════
def _chave(palavras, ic, ip):
    return " ".join(A._norm(w, ic, ip) for w, _l, _r in palavras).strip()


def unidades_pdf(caminho, ic, ip):
    """[(chave, [(palavra, 'p.N', rect)])] por linha de texto + aviso se parecer escaneado."""
    with fitz.open(caminho) as doc:
        aviso = ""
        chars = sum(len((p.get_text() or "").strip()) for p in doc)
        if chars < 30 * max(1, len(doc)) * 0.2:
            aviso = "quase não tem texto (parece escaneado): só dá para comparar PDF com texto; use “Preparar para protocolo › OCR” antes."
        unidades = [(k, [(w, f"p.{p + 1}", r) for w, p, r in pals]) for k, pals in A._linhas(doc, ic, ip)]
        return unidades, aviso, len(doc)


def _texto_de_paragrafo(p):
    partes = []
    for el in p.iter():
        t = el.tag
        if t == W + "t":
            partes.append(el.text or "")
        elif t == W + "tab":
            partes.append("\t")
        elif t in (W + "br", W + "cr"):
            partes.append(" ")
        elif t == W + "noBreakHyphen":
            partes.append("-")
    return "".join(partes)


def unidades_docx(caminho, ic, ip):
    """[(chave, [(palavra, '¶ N' ou 'tabela T, linha R', None)])]: um item por parágrafo e por linha de tabela."""
    try:
        with zipfile.ZipFile(caminho) as z:
            raiz = etree.fromstring(z.read("word/document.xml"))
    except (zipfile.BadZipFile, KeyError) as e:
        raise ErroComparacao(f"não consegui abrir o Word: {e}")
    corpo = raiz.find(W + "body")
    unidades, cont = [], {"par": 0, "tab": 0}

    def juntar(texto, local):
        pals = [(w, local, None) for w in texto.split()]
        if pals:
            unidades.append((_chave(pals, ic, ip), pals))

    def percorrer(no):
        for filho in no:
            if not isinstance(filho.tag, str):
                continue
            if filho.tag == W + "p":
                texto = _texto_de_paragrafo(filho)
                if texto.strip():
                    cont["par"] += 1
                    juntar(texto, f"¶ {cont['par']}")
            elif filho.tag == W + "tbl":
                cont["tab"] += 1
                for r, tr in enumerate(filho.iter(W + "tr"), 1):
                    celulas = [" ".join(_texto_de_paragrafo(p) for p in tc.iter(W + "p")) for tc in tr.findall(W + "tc")]
                    juntar(" | ".join(c.strip() for c in celulas), f"tabela {cont['tab']}, linha {r}")
            elif filho.tag == W + "sdt":
                conteudo = filho.find(W + "sdtContent")
                if conteudo is not None:
                    percorrer(conteudo)

    if corpo is not None:
        percorrer(corpo)
    return unidades, "", None


def _numero(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "VERDADEIRO" if v else "FALSO"
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(round(v, 10))
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.isoformat(sep=" ")[:19]
    return str(v)


def ler_xlsx(caminho):
    """{planilha: [(numero_da_linha, [(formula_ou_valor, valor_calculado), ...])]} só com as linhas que têm algo."""
    import openpyxl
    try:
        wb_f = openpyxl.load_workbook(caminho, read_only=True, data_only=False)
        wb_v = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
    except Exception as e:
        raise ErroComparacao(f"não consegui abrir o Excel: {e}")
    saida = {}
    try:
        for ws in wb_f.worksheets:
            wsv = wb_v[ws.title]
            linhas = []
            for r, (fa, va) in enumerate(zip_longest(ws.iter_rows(values_only=True), wsv.iter_rows(values_only=True)), 1):
                fa, va = fa or (), va or ()
                celulas = []
                for f, v in zip_longest(fa, va):
                    f = _numero(f)
                    v = _numero(v) if f.startswith("=") else f
                    celulas.append((f, v))
                while celulas and not celulas[-1][0]:
                    celulas.pop()
                if celulas:
                    linhas.append((r, celulas))
            saida[ws.title] = linhas
    finally:
        wb_f.close()
        wb_v.close()
    return saida


def unidades_xlsx(caminho, ic, ip):
    """Para comparar o Excel com outro tipo: uma 'linha de texto' por linha da planilha (o valor mostrado em cada célula)."""
    unidades = []
    for nome, linhas in ler_xlsx(caminho).items():
        for r, celulas in linhas:
            texto = " ".join(v for _f, v in celulas if v)
            pals = [(w, f"{nome}, linha {r}", None) for w in texto.split()]
            if pals:
                unidades.append((_chave(pals, ic, ip), pals))
    return unidades, "", None


_LEITORES = {"pdf": unidades_pdf, "docx": unidades_docx, "xlsx": unidades_xlsx}


# ══════════════════════════════════════════════════════════════════════════════
#  Diferenças de texto (PDF/Word, em qualquer combinação)
# ══════════════════════════════════════════════════════════════════════════════
def _mudanca(rem, add, bloco_a, bloco_b):
    return {"tipo": "alterado" if (rem and add) else ("removido" if rem else "adicionado"),
            "local_a": rem[0][1] if rem else (bloco_a[0][1] if bloco_a else ""),
            "local_b": add[0][1] if add else (bloco_b[0][1] if bloco_b else ""),
            "antes": " ".join(A._texto(g) for g in A._grupos(rem)), "depois": " ".join(A._texto(g) for g in A._grupos(add))}


def _diferencas_unidades(ua, ub, ic, ip):
    """Parágrafo a parágrafo e, dentro dos que mudaram, palavra a palavra."""
    sm = difflib.SequenceMatcher(None, [k for k, _ in ua], [k for k, _ in ub], autojunk=False)
    mudancas, rem_total, add_total = [], [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        bloco_a = [w for _k, pals in ua[i1:i2] for w in pals]
        bloco_b = [w for _k, pals in ub[j1:j2] for w in pals]
        if tag == "replace":
            pares = A._diferencas_palavras(bloco_a, bloco_b, ic, ip)
        elif tag == "delete":
            pares = [(bloco_a, [])]
        else:
            pares = [([], bloco_b)]
        for rem, add in pares:
            if rem or add:
                rem_total.extend(rem)
                add_total.extend(add)
                mudancas.append(_mudanca(rem, add, bloco_a, bloco_b))
    return mudancas, rem_total, add_total


def _diferencas_palavras_soltas(ua, ub, ic, ip):
    """Para tipos diferentes (a quebra de linhas não combina): compara o texto todo, palavra a palavra."""
    wa = [w for _k, pals in ua for w in pals]
    wb = [w for _k, pals in ub for w in pals]
    ka = [A._norm(w, ic, ip) for w, _l, _r in wa]
    kb = [A._norm(w, ic, ip) for w, _l, _r in wb]
    mudancas, rem_total, add_total = [], [], []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ka, kb, autojunk=False).get_opcodes():
        if tag == "equal":
            continue
        rem, add = wa[i1:i2], wb[j1:j2]
        # junta ao redor só o necessário para o lugar (a palavra anterior serve de referência quando um dos lados está vazio)
        ref_a = [wa[max(0, i1 - 1)]] if wa and not rem else []
        ref_b = [wb[max(0, j1 - 1)]] if wb and not add else []
        rem_total.extend(rem)
        add_total.extend(add)
        mudancas.append(_mudanca(rem, add, ref_a, ref_b))
    return mudancas, rem_total, add_total


# ══════════════════════════════════════════════════════════════════════════════
#  Excel × Excel
# ══════════════════════════════════════════════════════════════════════════════
def _col(n):
    s = ""
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _normal_celula(f, ic, ip):
    t = f.strip()
    if ic:
        t = t.lower()
    if ip:
        t = re.sub(r"[^\w]", "", t, flags=re.UNICODE)
    return t


def _mostrar(f, v):
    if f.startswith("=") and v != f:
        return f"{f}  (= {v})" if v else f
    return f


def _diferencas_xlsx(a, b, ic, ip):
    pa, pb = ler_xlsx(a), ler_xlsx(b)
    mudancas, n_rem, n_add = [], 0, 0
    for nome in pa:
        if nome not in pb:
            mudancas.append({"tipo": "removido", "local_a": nome, "local_b": "", "antes": f"planilha inteira ({len(pa[nome])} linha(s))", "depois": ""})
            n_rem += sum(len(c) for _r, c in pa[nome])
    for nome in pb:
        if nome not in pa:
            mudancas.append({"tipo": "adicionado", "local_a": "", "local_b": nome, "antes": "", "depois": f"planilha inteira ({len(pb[nome])} linha(s))"})
            n_add += sum(len(c) for _r, c in pb[nome])
    for nome, la in pa.items():
        if nome not in pb:
            continue
        lb = pb[nome]
        chaves_a = [tuple(_normal_celula(f, ic, ip) for f, _v in c) for _r, c in la]
        chaves_b = [tuple(_normal_celula(f, ic, ip) for f, _v in c) for _r, c in lb]
        if len(la) > LIMITE_LINHAS_ALINHAR or len(lb) > LIMITE_LINHAS_ALINHAR:
            ops = [("replace", 0, len(la), 0, len(lb))]
        else:
            ops = difflib.SequenceMatcher(None, chaves_a, chaves_b, autojunk=False).get_opcodes()
        for tag, i1, i2, j1, j2 in ops:
            if tag == "equal":
                continue
            comuns = min(i2 - i1, j2 - j1) if tag == "replace" else 0
            for k in range(comuns):                              # linhas que se correspondem: compara célula a célula
                ra, ca = la[i1 + k]
                rb, cb = lb[j1 + k]
                for c in range(max(len(ca), len(cb))):
                    fa, va = ca[c] if c < len(ca) else ("", "")
                    fb, vb = cb[c] if c < len(cb) else ("", "")
                    if _normal_celula(fa, ic, ip) == _normal_celula(fb, ic, ip):
                        continue
                    n_rem += 1 if fa else 0
                    n_add += 1 if fb else 0
                    mudancas.append({"tipo": "alterado" if (fa and fb) else ("removido" if fa else "adicionado"),
                                     "local_a": f"{nome}!{_col(c)}{ra}" if fa else "", "local_b": f"{nome}!{_col(c)}{rb}" if fb else "",
                                     "antes": _mostrar(fa, va), "depois": _mostrar(fb, vb)})
            for r, celulas in la[i1 + comuns:i2]:                 # linhas que só existem em A
                n_rem += len(celulas)
                mudancas.append({"tipo": "removido", "local_a": f"{nome}!linha {r}", "local_b": "",
                                 "antes": " | ".join(v for _f, v in celulas)[:300], "depois": ""})
            for r, celulas in lb[j1 + comuns:j2]:                 # linhas que só existem em B
                n_add += len(celulas)
                mudancas.append({"tipo": "adicionado", "local_a": "", "local_b": f"{nome}!linha {r}", "antes": "",
                                 "depois": " | ".join(v for _f, v in celulas)[:300]})
    return mudancas, n_rem, n_add


# ══════════════════════════════════════════════════════════════════════════════
#  Saídas
# ══════════════════════════════════════════════════════════════════════════════
def _marcar_pdf(caminho, palavras, cor, pasta, base):
    """Grava <base>_comparado.pdf com as palavras marcadas (só as que têm rect, ou seja, as do PDF)."""
    por_pag = {}
    for _w, local, rect in palavras:
        if rect is not None and local.startswith("p."):
            por_pag.setdefault(int(local[2:]) - 1, []).append(rect)
    if not por_pag:
        return None
    with fitz.open(caminho) as doc:
        for p, rects in por_pag.items():
            try:
                ann = doc[p].add_highlight_annot(quads=[r.quad for r in rects])
                ann.set_colors(stroke=cor)
                ann.update()
            except Exception:
                pass
        destino = A._livre(os.path.join(pasta, base + "_comparado.pdf"))
        doc.save(destino, garbage=3, deflate=True)
    return destino


def _lista_xlsx(destino, mudancas):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Diferenças"
    ws.append(["Nº", "O que houve", "Onde (A)", "Onde (B)", "Antes (A)", "Depois (B)"])
    for c in ws[1]:
        c.font = Font(bold=True)
    nomes = {"alterado": "mudou", "removido": "saiu", "adicionado": "entrou"}
    for i, m in enumerate(mudancas, 1):
        ws.append([i, nomes[m["tipo"]], m.get("local_a", ""), m.get("local_b", ""), m["antes"][:32000], m["depois"][:32000]])
        cor = {"alterado": "FFF2CC", "removido": "FFD0D0", "adicionado": "CDF3D2"}[m["tipo"]]
        ws.cell(row=ws.max_row, column=2).fill = PatternFill("solid", fgColor=cor)
    for col, larg in zip("ABCDEF", (6, 12, 24, 24, 50, 50)):
        ws.column_dimensions[col].width = larg
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(destino)


def relatorio_pdf(destino, nome_a, nome_b, tipo_a, tipo_b, info_a, info_b, mudancas, aviso, n_rem, n_add, unidade):
    esc = lambda s: _html.escape(s, quote=False)
    linhas = []
    for i, m in enumerate(mudancas[:2000], 1):
        onde = []
        if m.get("local_a"):
            onde.append(f"A {esc(m['local_a'])}")
        if m.get("local_b"):
            onde.append(f"B {esc(m['local_b'])}")
        partes = [f'<b>{i}.</b> <span style="color:#666666">({" · ".join(onde)})</span> ']
        if m["antes"]:
            partes.append(f'<span style="background-color:#ffd0d0">− {esc(m["antes"][:600])}</span> ')
        if m["depois"]:
            partes.append(f'<span style="background-color:#cdf3d2">+ {esc(m["depois"][:600])}</span>')
        linhas.append("<p>" + "".join(partes) + "</p>")
    if len(mudancas) > 2000:
        linhas.append(f"<p>… e mais {len(mudancas) - 2000} diferença(s) (veja a lista em Excel, se foi gerada).</p>")
    corpo = (
        f"<h2>Comparação de arquivos</h2>"
        f"<p><b>A (antes):</b> {esc(nome_a)} — {ROTULO[tipo_a]}{(' — ' + info_a) if info_a else ''}<br/>"
        f"<b>B (depois):</b> {esc(nome_b)} — {ROTULO[tipo_b]}{(' — ' + info_b) if info_b else ''}<br/>"
        f"<span style='color:#666666'>Gerado em {datetime.datetime.now():%d/%m/%Y %H:%M}</span></p>"
        f"<p><b>{len(mudancas)}</b> diferença(s): <span style='background-color:#ffd0d0'>{n_rem} {unidade} saíram</span> "
        f"e <span style='background-color:#cdf3d2'>{n_add} {unidade} entraram</span>.</p>"
        + (f"<p style='color:#b45309'><b>Atenção:</b> {esc(aviso)}</p>" if aviso else "")
        + ("" if mudancas else "<p><b>Nenhuma diferença encontrada.</b></p>")
        + "".join(linhas))
    story = fitz.Story(html=f"<body style='font-size:10pt'>{corpo}</body>")
    escritor = fitz.DocumentWriter(destino)
    mais = 1
    while mais:
        dev = escritor.begin_page(fitz.Rect(0, 0, 595, 842))
        mais, _ = story.place(fitz.Rect(50, 50, 545, 792))
        story.draw(dev)
        escritor.end_page()
    escritor.close()


# ══════════════════════════════════════════════════════════════════════════════
#  Entrada única
# ══════════════════════════════════════════════════════════════════════════════
def comparar(a, b, pasta_saida, ignorar_caixa=False, ignorar_pontuacao=False, log=lambda m: None):
    """Compara A (antigo) e B (novo). Devolve {'mudancas','removidas','adicionadas','unidade','aviso','relatorio',
    'marcado_a','marcado_b','lista','arquivos','tipos'}. Cada mudança: tipo, local_a, local_b, antes, depois."""
    ta, tb = _verificar(a, "A"), _verificar(b, "B")
    nome_a, nome_b = os.path.basename(a), os.path.basename(b)       # nomes originais (o relatório cita estes)
    temporarios = tempfile.mkdtemp(prefix="cpdf_cmp_")
    try:
        a, b = _modernizar(a, "A", temporarios, log), _modernizar(b, "B", temporarios, log)
        return _comparar(a, b, ta, tb, nome_a, nome_b, pasta_saida, ignorar_caixa, ignorar_pontuacao, log)
    finally:
        shutil.rmtree(temporarios, ignore_errors=True)


def _modernizar(caminho, rotulo, pasta, log):
    """.doc/.xls → .docx/.xlsx (pelo Word/Excel instalado), numa pasta temporária. Os demais voltam como estão."""
    from modulos_central import protecao
    if not protecao.eh_legado(caminho):
        return caminho
    tipo = protecao.tipo_do_arquivo(caminho)
    destino = os.path.join(pasta, f"{rotulo}_convertido" + protecao.extensao_de_saida(caminho))
    log(f"   ⏳ {rotulo}: formato antigo, convertendo com o {'Word' if tipo == 'docx' else 'Excel'} (alguns segundos)…")
    try:
        protecao._usar_office(tipo, "desbloquear", caminho, destino, tirar_abrir=False)
    except protecao.ErroProtecao as e:
        raise ErroComparacao(f"não consegui converter o arquivo {rotulo} (formato antigo): {e}")
    return destino


def _comparar(a, b, ta, tb, nome_a, nome_b, pasta_saida, ignorar_caixa, ignorar_pontuacao, log):
    os.makedirs(pasta_saida, exist_ok=True)
    ic, ip = ignorar_caixa, ignorar_pontuacao
    base_a = re.sub(r"[^\w\- ]", "", os.path.splitext(nome_a)[0])[:60] or "A"
    base_b = re.sub(r"[^\w\- ]", "", os.path.splitext(nome_b)[0])[:60] or "B"
    log(f"   A: {ROTULO[ta]} · B: {ROTULO[tb]}")

    if ta == tb == "pdf":                                       # o motor antigo, que já marca A e B
        r = A.comparar(a, b, pasta_saida, ic, ip, log)
        for m in r["mudancas"]:
            m["local_a"] = f"p.{m['pag_a']}" if m.get("pag_a") else ""
            m["local_b"] = f"p.{m['pag_b']}" if m.get("pag_b") else ""
        r.update(unidade="palavra(s)", tipos=(ta, tb), lista=None)
        r.setdefault("marcado_a", None)
        r.setdefault("marcado_b", None)
        return r

    aviso = ""
    marcado_a = marcado_b = lista = None
    info_a = info_b = ""
    if ta == tb == "xlsx":
        mudancas, n_rem, n_add = _diferencas_xlsx(a, b, ic, ip)
        unidade = "célula(s)"
    else:
        ua, av_a, pags_a = _LEITORES[ta](a, ic, ip)
        ub, av_b, pags_b = _LEITORES[tb](b, ic, ip)
        aviso = " ".join(x for x in ((f"O arquivo A {av_a}" if av_a else ""), (f"O arquivo B {av_b}" if av_b else "")) if x)
        info_a = f"{pags_a} página(s)" if pags_a else ""
        info_b = f"{pags_b} página(s)" if pags_b else ""
        log(f"   A: {sum(len(p) for _k, p in ua)} palavra(s) · B: {sum(len(p) for _k, p in ub)} palavra(s)")
        if ta == tb:
            mudancas, rem_total, add_total = _diferencas_unidades(ua, ub, ic, ip)
        else:
            mudancas, rem_total, add_total = _diferencas_palavras_soltas(ua, ub, ic, ip)
            if "xlsx" in (ta, tb):
                aviso = (aviso + " " if aviso else "") + "Comparei o texto (o que cada célula mostra); fórmulas e formatação não entram nessa comparação."
        n_rem, n_add, unidade = len(rem_total), len(add_total), "palavra(s)"
        if ta == "pdf":
            marcado_a = _marcar_pdf(a, rem_total, (1, 0.35, 0.35), pasta_saida, base_a)
        if tb == "pdf":
            marcado_b = _marcar_pdf(b, add_total, (0.35, 0.85, 0.4), pasta_saida, base_b)
    if "xlsx" in (ta, tb) and mudancas:
        lista = A._livre(os.path.join(pasta_saida, f"Diferencas_{base_a[:30]}_x_{base_b[:30]}.xlsx"))
        _lista_xlsx(lista, mudancas)
    rel = A._livre(os.path.join(pasta_saida, f"Comparacao_{base_a[:30]}_x_{base_b[:30]}.pdf"))
    relatorio_pdf(rel, nome_a, nome_b, ta, tb, info_a, info_b, mudancas, aviso, n_rem, n_add, unidade)
    arquivos = [x for x in (marcado_a, marcado_b, lista, rel) if x]
    return {"mudancas": mudancas, "removidas": n_rem, "adicionadas": n_add, "unidade": unidade, "aviso": aviso.strip(), "relatorio": rel,
            "marcado_a": marcado_a, "marcado_b": marcado_b, "lista": lista, "arquivos": arquivos, "tipos": (ta, tb)}
