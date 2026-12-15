# -*- coding: utf-8 -*-
"""
analise_pdf.py — lógica (sem tela) da Fase 3:
  • ÍNDICE de pastas: texto de todos os PDFs guardado num banco local (SQLite FTS5) para pesquisar em segundos;
  • COMPARAR dois PDFs (duas versões de um contrato): o que saiu, o que entrou, com marca-texto nos dois e um relatório;
  • FORMULÁRIOS: listar campos, preencher (um a um ou em lote a partir de uma planilha) e achatar.
Tudo local e offline. Os PDFs originais nunca são alterados.
"""
import datetime
import difflib
import html as _html
import os
import re
import sqlite3
import time
import unicodedata

import fitz

# ══════════════════════════════════════════════════════════════════════════════
#  1) ÍNDICE DE PASTAS
# ══════════════════════════════════════════════════════════════════════════════
MIN_CARACTERES_PAGINA = 20          # abaixo disso a página é tratada como escaneada (sem texto)


def pasta_do_indice():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "CentralPDF")


def abrir_indice(banco=None):
    """Abre (e cria, se preciso) o banco do índice."""
    banco = banco or os.path.join(pasta_do_indice(), "indice_pdf.sqlite")
    os.makedirs(os.path.dirname(banco), exist_ok=True)
    con = sqlite3.connect(banco, timeout=30)
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("""CREATE TABLE IF NOT EXISTS arquivos (
        id INTEGER PRIMARY KEY, caminho TEXT UNIQUE, tam INTEGER, mtime REAL, paginas INTEGER, ocr INTEGER, quando REAL)""")
    con.execute("""CREATE VIRTUAL TABLE IF NOT EXISTS texto_paginas USING fts5(
        texto, arquivo_id UNINDEXED, pagina UNINDEXED, tokenize='unicode61 remove_diacritics 2')""")
    # busca por significado (busca_semantica.py): um vetor por trecho de página; vetor_arquivos diz quais arquivos já foram vetorizados
    con.execute("""CREATE TABLE IF NOT EXISTS vetor_arquivos (
        arquivo_id INTEGER PRIMARY KEY, modelo TEXT, tam INTEGER, mtime REAL, trechos INTEGER, quando REAL)""")
    con.execute("""CREATE TABLE IF NOT EXISTS vetores (
        id INTEGER PRIMARY KEY, arquivo_id INTEGER, pagina INTEGER, ini INTEGER, fim INTEGER, vec BLOB)""")
    con.execute("CREATE INDEX IF NOT EXISTS ix_vetores_arquivo ON vetores(arquivo_id)")
    return con


def _apagar_vetores(con, arquivo_id=None):
    """Tira os vetores (busca por significado) de um arquivo, ou de todos. Chamar dentro de `with con:`."""
    if arquivo_id is None:
        con.execute("DELETE FROM vetores")
        con.execute("DELETE FROM vetor_arquivos")
    else:
        con.execute("DELETE FROM vetores WHERE arquivo_id=?", (arquivo_id,))
        con.execute("DELETE FROM vetor_arquivos WHERE arquivo_id=?", (arquivo_id,))


def _chave(caminho):
    return os.path.normcase(os.path.abspath(caminho))


def _ocr_pagina(page, tesseract=None, lang="por"):
    import pytesseract
    from PIL import Image
    if tesseract:
        pytesseract.pytesseract.tesseract_cmd = tesseract
    pix = page.get_pixmap(matrix=fitz.Matrix(200 / 72, 200 / 72), alpha=False)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    try:
        return pytesseract.image_to_string(img, lang=lang) or ""
    except Exception:
        return pytesseract.image_to_string(img) or ""


def _listar_pdfs(entradas, recursivo=True):
    achados = []
    for e in entradas:
        e = e.strip()
        if os.path.isfile(e) and e.lower().endswith(".pdf"):
            achados.append((e, e))
        elif os.path.isdir(e):
            if recursivo:
                for raiz, _ds, fs in os.walk(e):
                    for f in fs:
                        if f.lower().endswith(".pdf"):
                            achados.append((os.path.join(raiz, f), e))
            else:
                for f in os.listdir(e):
                    if f.lower().endswith(".pdf"):
                        achados.append((os.path.join(e, f), e))
    return achados


def indexar(con, entradas, recursivo=True, ocr=False, tesseract=None, log=lambda m: None, cancelado=lambda: False,
            progresso=lambda i, n: None):
    """Põe no índice os PDFs das pastas/arquivos em `entradas`. Só refaz o que mudou (tamanho/data).
    Devolve {'novos', 'atualizados', 'iguais', 'removidos', 'erros', 'paginas'}."""
    res = {"novos": 0, "atualizados": 0, "iguais": 0, "removidos": 0, "erros": 0, "paginas": 0}
    achados = _listar_pdfs(entradas, recursivo)
    vistos = set()
    for i, (cam, _raiz) in enumerate(achados, 1):
        if cancelado():
            log("⏹ Cancelado.")
            return res
        progresso(i, len(achados))
        k = _chave(cam)
        vistos.add(k)
        try:
            st = os.stat(cam)
        except OSError:
            continue
        lin = con.execute("SELECT id, tam, mtime, ocr FROM arquivos WHERE caminho=?", (k,)).fetchone()
        if lin and lin[1] == st.st_size and abs(lin[2] - st.st_mtime) < 1 and (lin[3] or not ocr):
            res["iguais"] += 1
            continue
        try:
            with fitz.open(cam) as doc:
                if doc.needs_pass:
                    log(f"   ⚠ {os.path.basename(cam)}: protegido por senha (pulado)")
                    res["erros"] += 1
                    continue
                textos, usou_ocr = [], False
                for pg in doc:
                    t = pg.get_text() or ""
                    if ocr and len(re.sub(r"\s+", "", t)) < MIN_CARACTERES_PAGINA:
                        try:
                            t = _ocr_pagina(pg, tesseract)
                            usou_ocr = True
                        except Exception as e:
                            log(f"   ⚠ OCR falhou em {os.path.basename(cam)} p.{pg.number + 1}: {str(e)[:80]}")
                    textos.append(t)
                n = len(textos)
        except Exception as e:
            log(f"   ⚠ {os.path.basename(cam)}: {str(e)[:100]}")
            res["erros"] += 1
            continue
        with con:
            if lin:
                con.execute("DELETE FROM texto_paginas WHERE arquivo_id=?", (lin[0],))
                _apagar_vetores(con, lin[0])                     # o texto mudou: os vetores antigos não valem mais
                con.execute("UPDATE arquivos SET tam=?, mtime=?, paginas=?, ocr=?, quando=? WHERE id=?",
                            (st.st_size, st.st_mtime, n, int(ocr), time.time(), lin[0]))
                aid = lin[0]
                res["atualizados"] += 1
            else:
                aid = con.execute("INSERT INTO arquivos (caminho, tam, mtime, paginas, ocr, quando) VALUES (?,?,?,?,?,?)",
                                  (k, st.st_size, st.st_mtime, n, int(ocr), time.time())).lastrowid
                res["novos"] += 1
            con.executemany("INSERT INTO texto_paginas (texto, arquivo_id, pagina) VALUES (?,?,?)",
                            [(t, aid, p + 1) for p, t in enumerate(textos)])
        res["paginas"] += n
    # tira do índice o que sumiu das pastas indexadas
    pastas = [_chave(e) for e in entradas if os.path.isdir(e)]
    if pastas:
        for aid, cam in con.execute("SELECT id, caminho FROM arquivos").fetchall():
            if cam in vistos:
                continue
            if any(cam.startswith(p + os.sep) for p in pastas) and not os.path.isfile(cam):
                with con:
                    con.execute("DELETE FROM texto_paginas WHERE arquivo_id=?", (aid,))
                    _apagar_vetores(con, aid)
                    con.execute("DELETE FROM arquivos WHERE id=?", (aid,))
                res["removidos"] += 1
    return res


def estatisticas(con):
    a, p = con.execute("SELECT COUNT(*), COALESCE(SUM(paginas),0) FROM arquivos").fetchone()
    q = con.execute("SELECT MAX(quando) FROM arquivos").fetchone()[0]
    return {"arquivos": a, "paginas": p, "quando": datetime.datetime.fromtimestamp(q) if q else None}


def esquecer(con, pasta=None):
    """Tira do índice os arquivos de `pasta` (ou tudo, se None)."""
    with con:
        if pasta is None:
            con.execute("DELETE FROM texto_paginas")
            _apagar_vetores(con)
            con.execute("DELETE FROM arquivos")
            return
        p = _chave(pasta)
        for aid, cam in con.execute("SELECT id, caminho FROM arquivos").fetchall():
            if cam == p or cam.startswith(p + os.sep):
                con.execute("DELETE FROM texto_paginas WHERE arquivo_id=?", (aid,))
                _apagar_vetores(con, aid)
                con.execute("DELETE FROM arquivos WHERE id=?", (aid,))


def consulta_fts(texto, prefixo=False):
    """Texto digitado → consulta FTS5.  palavras = todas (E);  "frase exata";  -palavra = não pode aparecer;
    ou = qualquer uma (OU)."""
    partes = re.findall(r'-?"[^"]+"|\S+', texto or "")
    incluir, excluir, ou = [], [], False
    for p in partes:
        neg = p.startswith("-")
        p = p[1:] if neg else p
        if p.upper() in ("OU", "OR"):
            ou = True
            continue
        if p.startswith('"') and p.endswith('"') and len(p) > 2:
            termo = '"' + p[1:-1].replace('"', "") + '"'
        else:
            pal = re.sub(r"[^\w]", "", p, flags=re.UNICODE)
            if not pal:
                continue
            termo = f'"{pal}"' + ("*" if prefixo else "")
        (excluir if neg else incluir).append(termo)
    if not incluir:
        raise ValueError("Escreva pelo menos uma palavra para procurar.")
    q = (" OR " if ou else " AND ").join(incluir)
    if excluir:
        q = f"({q}) NOT ({' OR '.join(excluir)})"
    return q


def buscar(con, texto, prefixo=False, pastas=None, limite=500):
    """Pesquisa no índice. Devolve [{'caminho','pagina','trecho'}] das mais para as menos relevantes."""
    q = consulta_fts(texto, prefixo)
    sql = ("SELECT a.caminho, p.pagina, snippet(texto_paginas, 0, '«', '»', ' … ', 14) "
           "FROM texto_paginas p JOIN arquivos a ON a.id = p.arquivo_id WHERE texto_paginas MATCH ? ORDER BY rank LIMIT ?")
    achados = []
    prefs = [_chave(x) for x in (pastas or [])]
    for cam, pag, trecho in con.execute(sql, (q, limite * (4 if prefs else 1))).fetchall():
        if prefs and not any(cam == p or cam.startswith(p + os.sep) for p in prefs):
            continue
        achados.append({"caminho": cam, "pagina": int(pag), "trecho": " ".join(trecho.split())})
        if len(achados) >= limite:
            break
    return achados


def extrair_achados(achados, saida):
    """Junta num PDF novo as páginas achadas (sem repetir). Devolve o nº de páginas."""
    novo = fitz.open()
    feitos = set()
    for a in achados:
        chave = (a["caminho"], a["pagina"])
        if chave in feitos or not os.path.isfile(a["caminho"]):
            continue
        feitos.add(chave)
        with fitz.open(a["caminho"]) as d:
            novo.insert_pdf(d, from_page=a["pagina"] - 1, to_page=a["pagina"] - 1)
    n = len(novo)
    if n:
        novo.save(saida, garbage=3, deflate=True)
    novo.close()
    return n


# ══════════════════════════════════════════════════════════════════════════════
#  2) COMPARAR DOIS PDFs
# ══════════════════════════════════════════════════════════════════════════════
def _norm(palavra, ignorar_caixa, ignorar_pontuacao):
    p = palavra
    if ignorar_pontuacao:
        p = re.sub(r"[^\w]", "", p, flags=re.UNICODE)
    if ignorar_caixa:
        p = p.lower()
    return p


def _linhas(doc, ignorar_caixa, ignorar_pontuacao):
    """[(chave_da_linha, [(palavra, pagina, rect), …])] na ordem de leitura. Uma linha = uma linha de texto da página."""
    linhas = []
    for pg in doc:
        porlinha = {}
        ordem = []
        for x0, y0, x1, y1, w, bloco, lin, _n in pg.get_text("words"):
            k = (bloco, lin)
            if k not in porlinha:
                porlinha[k] = []
                ordem.append(k)
            porlinha[k].append((w, pg.number, fitz.Rect(x0, y0, x1, y1)))
        for k in ordem:
            pals = porlinha[k]
            chave = " ".join(_norm(w, ignorar_caixa, ignorar_pontuacao) for w, _p, _r in pals).strip()
            if chave:
                linhas.append((chave, pals))
    return linhas


def _texto(pals):
    return " ".join(w for w, _p, _r in pals)


def _diferencas_palavras(pa, pb, ignorar_caixa, ignorar_pontuacao):
    """Diferença palavra a palavra entre duas linhas (ou blocos de linhas) → (removidas de A, adicionadas em B)."""
    ka = [_norm(w, ignorar_caixa, ignorar_pontuacao) for w, _p, _r in pa]
    kb = [_norm(w, ignorar_caixa, ignorar_pontuacao) for w, _p, _r in pb]
    pares = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ka, kb, autojunk=False).get_opcodes():
        if tag != "equal":
            pares.append((pa[i1:i2], pb[j1:j2]))
    return pares


def _grupos(pals):
    """Agrupa palavras consecutivas (mesma página) para listar como um trecho só."""
    grupos, atual = [], []
    for w in pals:
        if atual and w[1] != atual[-1][1]:
            grupos.append(atual)
            atual = []
        atual.append(w)
    if atual:
        grupos.append(atual)
    return grupos


def comparar(pdf_a, pdf_b, pasta_saida, ignorar_caixa=False, ignorar_pontuacao=False, log=lambda m: None):
    """Compara o texto de duas versões. Grava, em `pasta_saida`:
         • <A>_comparado.pdf — cópia do A com o que SAIU marcado de vermelho;
         • <B>_comparado.pdf — cópia do B com o que ENTROU marcado de verde;
         • Comparacao_<A>_x_<B>.pdf — relatório com a lista das diferenças.
       Devolve {'mudancas': [...], 'arquivos': [...], 'removidas': n, 'adicionadas': n, 'aviso': str}."""
    os.makedirs(pasta_saida, exist_ok=True)
    doc_a, doc_b = fitz.open(pdf_a), fitz.open(pdf_b)
    try:
        aviso = ""
        for rot, d in (("A", doc_a), ("B", doc_b)):
            chars = sum(len((p.get_text() or "").strip()) for p in d)
            if chars < 30 * max(1, len(d)) * 0.2:
                aviso += (f"O arquivo {rot} quase não tem texto (parece escaneado): a comparação só funciona em PDF com texto. "
                          "Use “Preparar para protocolo › OCR” antes. ")
        la = _linhas(doc_a, ignorar_caixa, ignorar_pontuacao)
        lb = _linhas(doc_b, ignorar_caixa, ignorar_pontuacao)
        log(f"   A: {len(doc_a)} página(s), {len(la)} linha(s) · B: {len(doc_b)} página(s), {len(lb)} linha(s)")
        sm = difflib.SequenceMatcher(None, [k for k, _ in la], [k for k, _ in lb], autojunk=False)
        mudancas, rem_total, add_total = [], [], []
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                continue
            bloco_a = [w for _k, pals in la[i1:i2] for w in pals]
            bloco_b = [w for _k, pals in lb[j1:j2] for w in pals]
            if tag == "replace":
                pares = _diferencas_palavras(bloco_a, bloco_b, ignorar_caixa, ignorar_pontuacao)
            elif tag == "delete":
                pares = [(bloco_a, [])]
            else:
                pares = [([], bloco_b)]
            for rem, add in pares:                                  # cada trecho que mudou vira um item da lista
                if not rem and not add:
                    continue
                rem_total.extend(rem)
                add_total.extend(add)
                pag_a = (rem[0][1] + 1) if rem else ((bloco_a[0][1] + 1) if bloco_a else None)
                pag_b = (add[0][1] + 1) if add else ((bloco_b[0][1] + 1) if bloco_b else None)
                mudancas.append({"tipo": "alterado" if (rem and add) else ("removido" if rem else "adicionado"),
                                 "pag_a": pag_a, "pag_b": pag_b,
                                 "antes": " ".join(_texto(g) for g in _grupos(rem)),
                                 "depois": " ".join(_texto(g) for g in _grupos(add))})
        base_a = re.sub(r"[^\w\- ]", "", os.path.splitext(os.path.basename(pdf_a))[0])[:60]
        base_b = re.sub(r"[^\w\- ]", "", os.path.splitext(os.path.basename(pdf_b))[0])[:60]
        arquivos = []
        marcados = {}
        for lado, doc, marcadas, cor, base in (("a", doc_a, rem_total, (1, 0.35, 0.35), base_a), ("b", doc_b, add_total, (0.35, 0.85, 0.4), base_b)):
            por_pag = {}
            for _w, p, r in marcadas:
                por_pag.setdefault(p, []).append(r)
            for p, rects in por_pag.items():
                pg = doc[p]
                try:
                    ann = pg.add_highlight_annot(quads=[r.quad for r in rects])
                    ann.set_colors(stroke=cor)
                    ann.update()
                except Exception:
                    pass
            if marcadas:
                destino = _livre(os.path.join(pasta_saida, base + "_comparado.pdf"))
                doc.save(destino, garbage=3, deflate=True)
                arquivos.append(destino)
                marcados[lado] = destino
        rel = _livre(os.path.join(pasta_saida, f"Comparacao_{base_a[:30]}_x_{base_b[:30]}.pdf"))
        _relatorio(rel, os.path.basename(pdf_a), os.path.basename(pdf_b), len(doc_a), len(doc_b), mudancas, aviso,
                   len(rem_total), len(add_total))
        arquivos.append(rel)
        return {"mudancas": mudancas, "arquivos": arquivos, "removidas": len(rem_total), "adicionadas": len(add_total),
                "aviso": aviso.strip(), "relatorio": rel, "marcado_a": marcados.get("a"), "marcado_b": marcados.get("b")}
    finally:
        doc_a.close()
        doc_b.close()


def _livre(caminho):
    base, ext = os.path.splitext(caminho)
    cand, n = caminho, 2
    while os.path.exists(cand):
        cand = f"{base} ({n}){ext}"
        n += 1
    return cand


def _relatorio(destino, nome_a, nome_b, pags_a, pags_b, mudancas, aviso, n_rem, n_add):
    esc = lambda s: _html.escape(s, quote=False)
    linhas = []
    for i, m in enumerate(mudancas[:2000], 1):
        onde = []
        if m["pag_a"]:
            onde.append(f"A p.{m['pag_a']}")
        if m["pag_b"]:
            onde.append(f"B p.{m['pag_b']}")
        partes = [f'<b>{i}.</b> <span style="color:#666666">({" · ".join(onde)})</span> ']
        if m["antes"]:
            partes.append(f'<span style="background-color:#ffd0d0">− {esc(m["antes"][:600])}</span> ')
        if m["depois"]:
            partes.append(f'<span style="background-color:#cdf3d2">+ {esc(m["depois"][:600])}</span>')
        linhas.append("<p>" + "".join(partes) + "</p>")
    if len(mudancas) > 2000:
        linhas.append(f"<p>… e mais {len(mudancas) - 2000} diferença(s) (veja os PDFs marcados).</p>")
    corpo = (
        f"<h2>Comparação de PDFs</h2>"
        f"<p><b>A (antes):</b> {esc(nome_a)} — {pags_a} página(s)<br/><b>B (depois):</b> {esc(nome_b)} — {pags_b} página(s)<br/>"
        f"<span style='color:#666666'>Gerado em {datetime.datetime.now():%d/%m/%Y %H:%M}</span></p>"
        f"<p><b>{len(mudancas)}</b> trecho(s) com diferença: <span style='background-color:#ffd0d0'>{n_rem} palavra(s) saíram</span> "
        f"e <span style='background-color:#cdf3d2'>{n_add} palavra(s) entraram</span>.</p>"
        + (f"<p style='color:#b45309'><b>Atenção:</b> {esc(aviso)}</p>" if aviso else "")
        + ("" if mudancas else "<p><b>Nenhuma diferença de texto encontrada.</b></p>")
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
#  3) FORMULÁRIOS
# ══════════════════════════════════════════════════════════════════════════════
TIPOS_CAMPO = {fitz.PDF_WIDGET_TYPE_TEXT: "texto", fitz.PDF_WIDGET_TYPE_CHECKBOX: "caixa de seleção",
               fitz.PDF_WIDGET_TYPE_RADIOBUTTON: "opção única", fitz.PDF_WIDGET_TYPE_COMBOBOX: "lista suspensa",
               fitz.PDF_WIDGET_TYPE_LISTBOX: "lista", fitz.PDF_WIDGET_TYPE_BUTTON: "botão",
               fitz.PDF_WIDGET_TYPE_SIGNATURE: "assinatura"}
_VERDADEIRO = {"1", "sim", "s", "x", "true", "verdadeiro", "yes", "y", "on", "marcado", "ok"}


def sem_acento(t):
    return "".join(c for c in unicodedata.normalize("NFD", str(t)) if unicodedata.category(c) != "Mn")


def chave_campo(nome):
    """'Nome do Colaborador' → 'nomedocolaborador' (para casar o nome do campo com a coluna da planilha)."""
    return re.sub(r"[^a-z0-9]", "", sem_acento(nome).lower())


def listar_campos(doc):
    """[{'nome','tipo','valor','opcoes','pagina'}] — um item por campo (opções únicas do mesmo grupo viram um só)."""
    campos, vistos = [], {}
    for pg in doc:
        for w in (pg.widgets() or []):
            if w.field_type in (fitz.PDF_WIDGET_TYPE_BUTTON, fitz.PDF_WIDGET_TYPE_SIGNATURE):
                continue                                                     # botões e assinaturas não se preenchem
            nome = w.field_name or ""
            if nome in vistos:
                c = vistos[nome]
                if w.field_type == fitz.PDF_WIDGET_TYPE_RADIOBUTTON:
                    try:
                        c["opcoes"].append(w.on_state())
                    except Exception:
                        pass
                continue
            opcoes = []
            if w.field_type in (fitz.PDF_WIDGET_TYPE_COMBOBOX, fitz.PDF_WIDGET_TYPE_LISTBOX):
                opcoes = [str(o[0] if isinstance(o, (list, tuple)) else o) for o in (w.choice_values or [])]
            elif w.field_type == fitz.PDF_WIDGET_TYPE_RADIOBUTTON:
                try:
                    opcoes = [w.on_state()]
                except Exception:
                    opcoes = []
            c = {"nome": nome, "tipo": TIPOS_CAMPO.get(w.field_type, "outro"), "tipo_id": w.field_type,
                 "valor": "" if w.field_value in (None, "Off") else str(w.field_value), "opcoes": opcoes, "pagina": pg.number + 1}
            vistos[nome] = c
            campos.append(c)
    return campos


def _marcado(valor):
    return str(valor).strip().lower() in _VERDADEIRO


def aplicar_valores(doc, valores):
    """Preenche os campos (chave = nome do campo, sem diferenciar maiúsculas/acentos). Devolve (preenchidos, nao_achados)."""
    mapa = {chave_campo(k): v for k, v in valores.items()}
    feitos, usados = set(), set()
    for pg in doc:
        for w in (pg.widgets() or []):
            k = chave_campo(w.field_name or "")
            if k not in mapa:
                continue
            v = mapa[k]
            try:
                if w.field_type == fitz.PDF_WIDGET_TYPE_CHECKBOX:
                    w.field_value = w.on_state() if _marcado(v) else "Off"
                elif w.field_type == fitz.PDF_WIDGET_TYPE_RADIOBUTTON:
                    alvo = str(v).strip()
                    w.field_value = w.on_state() if alvo.lower() in (str(w.on_state()).lower(), "sim", "x", "true", "1") else "Off"
                elif w.field_type in (fitz.PDF_WIDGET_TYPE_TEXT, fitz.PDF_WIDGET_TYPE_COMBOBOX, fitz.PDF_WIDGET_TYPE_LISTBOX):
                    w.field_value = "" if v is None else str(v)
                else:
                    continue
                w.update()
                feitos.add(w.field_name)
                usados.add(k)
            except Exception:
                continue
    return sorted(feitos), [n for n in valores if chave_campo(n) not in usados]


def achatar_doc(doc, campos=True, comentarios=True):
    """Transforma campos de formulário e/ou comentários em conteúdo fixo da página (não dá mais para editar)."""
    doc.bake(annots=bool(comentarios), widgets=bool(campos))


def preencher(caminho, saida, valores, achatar=False):
    with fitz.open(caminho) as doc:
        feitos, faltaram = aplicar_valores(doc, valores)
        if achatar:
            achatar_doc(doc, True, False)
        doc.save(saida, garbage=3, deflate=True)
    return feitos, faltaram


def achatar(caminho, saida, campos=True, comentarios=True):
    with fitz.open(caminho) as doc:
        antes = sum(len(list(p.widgets() or [])) for p in doc) if campos else 0
        achatar_doc(doc, campos, comentarios)
        doc.save(saida, garbage=3, deflate=True)
    return antes


def ler_planilha(caminho):
    """Lê .xlsx/.xls/.csv e devolve (colunas, linhas) — linhas = [dict coluna→texto]."""
    import pandas as pd
    if caminho.lower().endswith(".csv"):
        try:
            df = pd.read_csv(caminho, sep=None, engine="python", dtype=str, encoding="utf-8-sig")
        except UnicodeDecodeError:
            df = pd.read_csv(caminho, sep=None, engine="python", dtype=str, encoding="latin-1")
    else:
        df = pd.read_excel(caminho, dtype=str)
    df = df.fillna("")
    return [str(c) for c in df.columns], df.to_dict("records")


def nome_de_arquivo(t):
    t = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", str(t)).strip().strip(".")
    return t[:100] or "sem_nome"


def preencher_em_lote(modelo, planilha, pasta_saida, coluna_nome=None, achatar=False, log=lambda m: None,
                      cancelado=lambda: False):
    """Um PDF preenchido por linha da planilha (colunas casadas com os campos pelo nome). Devolve a lista de arquivos."""
    colunas, linhas = ler_planilha(planilha)
    with fitz.open(modelo) as d:
        nomes = [c["nome"] for c in listar_campos(d)]
    casados = [c for c in colunas if chave_campo(c) in {chave_campo(n) for n in nomes}]
    if not casados:
        raise ValueError("Nenhuma coluna da planilha tem o mesmo nome de um campo do formulário.\n"
                         f"Colunas: {', '.join(colunas[:12])}\nCampos: {', '.join(nomes[:12])}")
    log(f"   {len(casados)} coluna(s) casam com campos: {', '.join(casados[:10])}" + (" …" if len(casados) > 10 else ""))
    os.makedirs(pasta_saida, exist_ok=True)
    base = os.path.splitext(os.path.basename(modelo))[0]
    gerados = []
    for i, lin in enumerate(linhas, 1):
        if cancelado():
            break
        nome = nome_de_arquivo(lin.get(coluna_nome, "") if coluna_nome else "") if coluna_nome and lin.get(coluna_nome) else f"{base}_{i:03d}"
        destino = _livre(os.path.join(pasta_saida, nome + ".pdf"))
        try:
            preencher(modelo, destino, {c: lin.get(c, "") for c in casados}, achatar)
            gerados.append(destino)
        except Exception as e:
            log(f"   ❌ linha {i}: {e}")
    return gerados
