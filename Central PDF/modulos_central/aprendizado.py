# -*- coding: utf-8 -*-
"""
aprendizado.py — MEMÓRIA LOCAL de classificação de documentos (Fase 4), sem internet e sem IA externa.

A pessoa mostra exemplos ("este PDF é um ATESTADO", "este é um LAUDO") ou aponta uma pasta já organizada; o programa guarda as
palavras de cada exemplo e, para um documento novo, diz de qual exemplo ele mais se parece (e, por isso, de qual tipo é), com
um grau de confiança. Cada correção da pessoa vira um exemplo novo: quanto mais se usa, mais acerta. Também aprende EMISSORES
(clínica, laboratório, empresa): um emissor que sempre manda o mesmo tipo de documento reforça a sugestão.

Como funciona (simples e explicável): cada documento vira um conjunto de "características" (palavras, pares de palavras, as
palavras do cabeçalho e números de identificação como CNPJ/CRM); a semelhança entre dois documentos é a de seus vetores TF-IDF
(cosseno). Tudo fica num arquivo SQLite local (%APPDATA%\\CentralPDF\\aprendizado.sqlite) que pode ser exportado e levado a outro PC.
"""
import collections
import json
import math
import os
import re
import sqlite3
import time
import unicodedata

import fitz

LIMITE_CHARS = 9000                 # quanto texto de cada documento é lido
CAB_LINHAS = 6                      # linhas do começo da 1ª página tratadas como "cabeçalho" (quem emitiu)
# limites para decidir o status da sugestão
SIM_CONFIANTE, MARGEM_CONFIANTE, SIM_REVISAR = 0.50, 0.10, 0.26
ST_CONFIANTE, ST_REVISAR, ST_DESCONHECIDO, ST_VAZIO = "confiante", "revisar", "desconhecido", "sem memória"

_PARADAS = set("""
de da do das dos e em para por com um uma que os as ao aos na no nas nos se foi ser sao como mais mas ou sua seu suas seus
este esta estes estas esse essa isso aquele aquela ate sobre entre apos sem sob ja nao sim the and of
""".split())
_RX_CNPJ = re.compile(r"\b(\d{2})[.\s]?(\d{3})[.\s]?(\d{3})\s*/?\s*(\d{4})\s*-?\s*(\d{2})\b")
_RX_REG = re.compile(r"\b(crm|crea|cro|oab|coren|crp|crf|crefito|crn)\s*[:/.\-]*\s*(?:[a-z]{2}\s*[:/.\-]*\s*)?(\d{3,7})\b", re.I)
_PALAVRAS_EMISSOR = ("ltda", "s/a", "s.a", "hospital", "clinica", "laboratorio", "instituto", "centro", "associacao", "fundacao",
                     "prefeitura", "secretaria", "cartorio", "escritorio", "consultorio", "unimed", "santa casa", "empresa",
                     "comercio", "servicos", "industria", "banco", "universidade", "faculdade", "colegio", "escola", "cnpj")


def pasta_dados():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "CentralPDF")


def sem_acento(t):
    return "".join(c for c in unicodedata.normalize("NFD", str(t)) if unicodedata.category(c) != "Mn")


def tokens(texto):
    """Palavras minúsculas, sem acento, só letras, com 3+ letras e fora da lista de palavras comuns."""
    t = sem_acento(texto).lower()
    return [w for w in re.findall(r"[a-z]{3,}", t) if w not in _PARADAS]


def _linhas(texto):
    return [re.sub(r"\s+", " ", l).strip() for l in texto.splitlines() if l.strip()]


def emissor_de(texto):
    """(chave, nome) de quem emitiu o documento, ou ("", ""): CNPJ se houver; senão a 1ª linha do cabeçalho que parece nome de
    empresa/clínica/órgão."""
    m = _RX_CNPJ.search(texto[:3000])
    linhas = _linhas(texto)[:CAB_LINHAS + 6]
    nome = ""
    for l in linhas:
        n = sem_acento(l).lower()
        if 4 <= len(l) <= 90 and any(p in n for p in _PALAVRAS_EMISSOR) and "cnpj" not in n[:5]:
            nome = l
            break
    if m:
        return "cnpj:" + "".join(m.groups()), nome
    if nome:
        return "nome:" + " ".join(tokens(nome))[:60], nome
    return "", ""


def extrair(texto):
    """Características de um documento: conjunto de strings (palavras, pares, cabeçalho, identificações)."""
    texto = (texto or "")[:LIMITE_CHARS]
    palavras = tokens(texto)[:1500]
    carac = set(palavras)
    carac.update(a + "_" + b for a, b in zip(palavras[:400], palavras[1:401]))
    cab = tokens(" ".join(_linhas(texto)[:CAB_LINHAS]))
    carac.update("cab:" + w for w in cab)
    for m in _RX_REG.finditer(texto):
        carac.add("reg:" + m.group(1).lower() + m.group(2))
    m = _RX_CNPJ.search(texto)
    if m:
        carac.add("id:cnpj" + "".join(m.groups()))
    return carac


def ler_texto(caminho, paginas=1, ocr=False, tesseract=None):
    """Texto das primeiras `paginas` páginas do PDF (ou da imagem, se OCR). Páginas sem texto passam pelo OCR se `ocr`."""
    partes = []
    if caminho.lower().endswith(".pdf"):
        with fitz.open(caminho) as doc:
            if doc.needs_pass:
                raise ValueError("PDF protegido por senha")
            for pg in list(doc)[:max(1, int(paginas))]:
                t = pg.get_text() or ""
                if ocr and len(re.sub(r"\s+", "", t)) < 20:
                    try:
                        from modulos_central import analise_pdf
                        t = analise_pdf._ocr_pagina(pg, tesseract)
                    except Exception:
                        pass
                partes.append(t)
    elif ocr and caminho.lower().endswith((".jpg", ".jpeg", ".png", ".tif", ".tiff")):
        import pytesseract
        from PIL import Image
        if tesseract:
            pytesseract.pytesseract.tesseract_cmd = tesseract
        with Image.open(caminho) as im:
            partes.append(pytesseract.image_to_string(im, lang="por") or "")
    return "\n".join(partes)[:LIMITE_CHARS]


class Memoria:
    """Guarda exemplos (rótulo + características) e sugere o rótulo de documentos novos."""

    def __init__(self, banco=None, modelo="tipo"):
        banco = banco or os.path.join(pasta_dados(), "aprendizado.sqlite")
        os.makedirs(os.path.dirname(banco), exist_ok=True)
        self.banco, self.modelo = banco, modelo
        self.con = sqlite3.connect(banco, timeout=30)
        self.con.execute("""CREATE TABLE IF NOT EXISTS exemplos (
            id INTEGER PRIMARY KEY, modelo TEXT, rotulo TEXT, chave TEXT, nome TEXT, origem TEXT, caracs TEXT,
            emissor TEXT, emissor_nome TEXT, quando REAL, UNIQUE(modelo, chave))""")
        self._cache = None

    def fechar(self):
        try:
            self.con.close()
        except Exception:
            pass

    # ── exemplos ─────────────────────────────────────────────────────────────
    @staticmethod
    def chave_do_arquivo(caminho):
        try:
            st = os.stat(caminho)
            return f"{os.path.normcase(os.path.abspath(caminho))}|{st.st_size}|{int(st.st_mtime)}"
        except OSError:
            return os.path.normcase(os.path.abspath(caminho))

    def adicionar(self, rotulo, texto, origem="", chave=None, nome=""):
        """Aprende um exemplo. Devolve 'novo', 'corrigido' (mesmo documento, rótulo diferente), 'igual' ou 'vazio' (sem texto)."""
        rotulo = re.sub(r"\s+", " ", str(rotulo)).strip()
        carac = extrair(texto)
        if not rotulo or len(carac) < 3:
            return "vazio"
        chave = chave or (self.chave_do_arquivo(origem) if origem else f"texto:{hash(frozenset(carac))}")
        emi, emi_nome = emissor_de(texto)
        lin = self.con.execute("SELECT id, rotulo FROM exemplos WHERE modelo=? AND chave=?", (self.modelo, chave)).fetchone()
        with self.con:
            if lin:
                if lin[1] == rotulo:
                    return "igual"
                self.con.execute("UPDATE exemplos SET rotulo=?, quando=? WHERE id=?", (rotulo, time.time(), lin[0]))
                self._cache = None
                return "corrigido"
            self.con.execute("INSERT INTO exemplos (modelo, rotulo, chave, nome, origem, caracs, emissor, emissor_nome, quando) VALUES (?,?,?,?,?,?,?,?,?)",
                             (self.modelo, rotulo, chave, nome or (os.path.basename(origem) if origem else ""), origem,
                              " ".join(sorted(carac)), emi, emi_nome, time.time()))
        self._cache = None
        return "novo"

    def rotulos(self):
        return dict(self.con.execute("SELECT rotulo, COUNT(*) FROM exemplos WHERE modelo=? GROUP BY rotulo ORDER BY 2 DESC", (self.modelo,)).fetchall())

    def total(self):
        return self.con.execute("SELECT COUNT(*) FROM exemplos WHERE modelo=?", (self.modelo,)).fetchone()[0]

    def renomear_rotulo(self, antigo, novo):
        novo = re.sub(r"\s+", " ", novo).strip()
        if novo:
            with self.con:
                self.con.execute("UPDATE exemplos SET rotulo=? WHERE modelo=? AND rotulo=?", (novo, self.modelo, antigo))
            self._cache = None

    def esquecer_rotulo(self, rotulo):
        with self.con:
            self.con.execute("DELETE FROM exemplos WHERE modelo=? AND rotulo=?", (self.modelo, rotulo))
        self._cache = None

    def esquecer_tudo(self):
        with self.con:
            self.con.execute("DELETE FROM exemplos WHERE modelo=?", (self.modelo,))
        self._cache = None

    # ── índice (TF-IDF) ──────────────────────────────────────────────────────
    def _indice(self):
        if self._cache is not None:
            return self._cache
        linhas = self.con.execute("SELECT id, rotulo, nome, emissor, caracs FROM exemplos WHERE modelo=?", (self.modelo,)).fetchall()
        n = len(linhas)
        df = collections.Counter()
        feats = []
        for _id, _r, _n, _e, carac in linhas:
            fs = set(carac.split())
            feats.append(fs)
            df.update(fs)
        idf = {f: math.log((n + 1) / (c + 0.5)) + 1.0 for f, c in df.items()}
        postings = collections.defaultdict(list)
        for i, fs in enumerate(feats):
            w = {f: idf[f] for f in fs}
            norma = math.sqrt(sum(v * v for v in w.values())) or 1.0
            for f, v in w.items():
                postings[f].append((i, v / norma))
        # emissor -> rótulos vistos
        emi = collections.defaultdict(collections.Counter)
        for _id, r, _n, e, _c in linhas:
            if e:
                emi[e][r] += 1
        self._cache = {"linhas": linhas, "idf": idf, "post": postings, "n": n, "emi": emi}
        return self._cache

    def _semelhancas(self, carac, excluir=None):
        ix = self._indice()
        conhecidas = [f for f in carac if f in ix["idf"]]
        if not conhecidas:
            return {}, 0
        w = {f: ix["idf"][f] for f in conhecidas}
        norma = math.sqrt(sum(v * v for v in w.values())) or 1.0
        sims = collections.defaultdict(float)
        for f, v in w.items():
            vq = v / norma
            for i, vi in ix["post"][f]:
                if i != excluir:
                    sims[i] += vq * vi
        return sims, len(conhecidas)

    def prever(self, texto, excluir=None, topo=3):
        """Sugestão para um documento: {'rotulo','confianca' (0-1),'status','alternativas','parecido_com','emissor','emissor_dica'}."""
        ix = self._indice()
        emi_chave, emi_nome = emissor_de(texto or "")
        res = {"rotulo": "", "confianca": 0.0, "status": ST_VAZIO, "alternativas": [], "parecido_com": "", "emissor": emi_nome,
               "emissor_dica": None}
        if ix["n"] == 0:
            return res
        carac = extrair(texto)
        sims, usadas = self._semelhancas(carac, excluir)
        por_rotulo = collections.defaultdict(list)
        melhor_ex = {}
        for i, s in sims.items():
            r = ix["linhas"][i][1]
            por_rotulo[r].append(s)
            if r not in melhor_ex or s > melhor_ex[r][0]:
                melhor_ex[r] = (s, ix["linhas"][i][2])
        score = {}
        for r, lst in por_rotulo.items():
            lst.sort(reverse=True)
            score[r] = 0.75 * lst[0] + 0.25 * (sum(lst[:3]) / len(lst[:3]))
        if emi_chave and emi_chave in ix["emi"]:                       # emissor conhecido: reforça o que ele costuma mandar
            cont = ix["emi"][emi_chave]
            tot = sum(cont.values())
            r, n = cont.most_common(1)[0]
            if tot >= 2 and n / tot >= 0.8:
                res["emissor_dica"] = (r, n, tot)
                score[r] = min(1.0, score.get(r, 0.0) + 0.10)
        if not score:
            res["status"] = ST_DESCONHECIDO
            return res
        ordem = sorted(score.items(), key=lambda kv: -kv[1])
        s1 = ordem[0][1]
        s2 = ordem[1][1] if len(ordem) > 1 else 0.0
        res["rotulo"] = ordem[0][0]
        res["alternativas"] = [(r, round(s, 3)) for r, s in ordem[:topo]]
        res["parecido_com"] = melhor_ex.get(ordem[0][0], (0, ""))[1]
        margem = (s1 - s2) / s1 if s1 > 0 else 0.0
        res["confianca"] = round(max(0.0, min(1.0, s1 * (0.6 + 0.4 * min(1.0, margem / 0.35)))), 3)
        if s1 >= SIM_CONFIANTE and margem >= MARGEM_CONFIANTE and usadas >= 4:
            res["status"] = ST_CONFIANTE
        elif s1 >= SIM_REVISAR and usadas >= 3:
            res["status"] = ST_REVISAR
        else:
            res["status"] = ST_DESCONHECIDO
        return res

    def avaliar(self, maximo=1200):
        """Acurácia estimada por validação "deixa um de fora": prevê cada exemplo usando todos os OUTROS. Só conta rótulos com 2+ exemplos."""
        ix = self._indice()
        linhas = ix["linhas"]
        cont = self.rotulos()
        pulo = max(1, len(linhas) // maximo)
        por_rot = collections.defaultdict(lambda: [0, 0])
        conf = collections.Counter()
        for i in range(0, len(linhas), pulo):
            _id, rot, _n, _e, carac = linhas[i]
            if cont.get(rot, 0) < 2:
                continue
            sims, _u = self._semelhancas(set(carac.split()), excluir=i)
            sc = collections.defaultdict(float)
            for j, s in sims.items():
                r2 = linhas[j][1]
                sc[r2] = max(sc[r2], s)
            prev = max(sc.items(), key=lambda kv: kv[1])[0] if sc else ""
            por_rot[rot][1] += 1
            if prev == rot:
                por_rot[rot][0] += 1
            else:
                conf[(rot, prev or "(nada)")] += 1
        total = sum(v[1] for v in por_rot.values())
        acertos = sum(v[0] for v in por_rot.values())
        return {"acuracia": (acertos / total) if total else None, "testados": total,
                "por_rotulo": {r: tuple(v) for r, v in por_rot.items()}, "confusoes": conf.most_common(8)}

    def palavras_chave(self, rotulo, n=8):
        """As palavras que mais distinguem este rótulo dos outros (para a pessoa conferir o que foi aprendido)."""
        ix = self._indice()
        dentro = collections.Counter()
        fora = collections.Counter()
        n_dentro = n_fora = 0
        for _id, r, _nm, _e, carac in ix["linhas"]:
            fs = {f for f in carac.split() if "_" not in f and ":" not in f}
            if r == rotulo:
                dentro.update(fs)
                n_dentro += 1
            else:
                fora.update(fs)
                n_fora += 1
        pont = []
        for f, c in dentro.items():
            if c < max(1, n_dentro * 0.5):
                continue
            pont.append((c / n_dentro - (fora[f] / n_fora if n_fora else 0), f))
        return [f for _s, f in sorted(pont, reverse=True)[:n]]

    def emissores(self):
        """[(nome do emissor, {rótulo: quantidade})] dos emissores já vistos."""
        out = {}
        for e, nome, r in self.con.execute("SELECT emissor, emissor_nome, rotulo FROM exemplos WHERE modelo=? AND emissor<>''", (self.modelo,)):
            chave = " ".join(tokens(nome)) or e                       # o mesmo nome com CNPJs diferentes (filiais) conta como um emissor
            d = out.setdefault(chave, [nome or e, collections.Counter()])
            d[1][r] += 1
        return sorted(((v[0], dict(v[1])) for v in out.values()), key=lambda kv: -sum(kv[1].values()))

    # ── levar a memória para outro PC ────────────────────────────────────────
    def exportar(self, caminho):
        linhas = self.con.execute("SELECT rotulo, chave, nome, origem, caracs, emissor, emissor_nome, quando FROM exemplos WHERE modelo=?",
                                  (self.modelo,)).fetchall()
        dados = {"formato": "central-pdf-memoria-1", "modelo": self.modelo,
                 "exemplos": [dict(zip(("rotulo", "chave", "nome", "origem", "caracs", "emissor", "emissor_nome", "quando"), l)) for l in linhas]}
        with open(caminho, "w", encoding="utf-8") as f:
            json.dump(dados, f, ensure_ascii=False)
        return len(linhas)

    def importar(self, caminho):
        with open(caminho, encoding="utf-8") as f:
            dados = json.load(f)
        if dados.get("formato") != "central-pdf-memoria-1":
            raise ValueError("Este arquivo não é uma memória exportada pelo Central PDF.")
        novos = 0
        with self.con:
            for e in dados.get("exemplos", []):
                try:
                    cur = self.con.execute(
                        "INSERT OR IGNORE INTO exemplos (modelo, rotulo, chave, nome, origem, caracs, emissor, emissor_nome, quando) VALUES (?,?,?,?,?,?,?,?,?)",
                        (self.modelo, e["rotulo"], e["chave"], e.get("nome", ""), "", e["caracs"], e.get("emissor", ""),
                         e.get("emissor_nome", ""), e.get("quando", time.time())))
                    novos += cur.rowcount
                except (KeyError, sqlite3.Error):
                    continue
        self._cache = None
        return novos
