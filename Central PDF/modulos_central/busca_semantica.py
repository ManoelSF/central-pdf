# -*- coding: utf-8 -*-
"""
busca_semantica.py — BUSCA POR SIGNIFICADO nos PDFs do índice (tudo local, sem internet).

A busca por palavras (analise_pdf.buscar) só acha o que está escrito igual. Aqui a pessoa descreve o que procura com as próprias
palavras ("contrato de aluguel com multa por rescisão") e o programa acha as páginas que TRATAM disso, mesmo escritas de outro jeito
("locação", "quebra do contrato", "indenização"). Como funciona:

  1. cada página do índice é cortada em trechos curtos (~650 caracteres) e cada trecho vira um VETOR (um "retrato do significado"),
     calculado por um modelo de embeddings pequeno que roda no próprio computador (llama.cpp, o mesmo programa da IA local);
  2. a pergunta também vira um vetor; as páginas mais parecidas (produto escalar, vetores normalizados) vêm primeiro;
  3. se a consulta tiver algo exato (um nome próprio, um número/código, uma frase entre aspas), as páginas que contêm esses termos sobem
     na lista (mistura RRF com a busca por palavras); consulta só por assunto usa apenas o significado.

Os vetores ficam no mesmo banco do índice (tabelas `vetores` e `vetor_arquivos`), só refazem o que mudou e somem junto com o arquivo.
Nada sai do computador: o modelo é baixado uma vez, com SHA-256 conferido, e funciona sem internet.
"""
import atexit
import os
import re
import threading
import time

import numpy as np

from modulos_central import analise_pdf as A
from modulos_central import ia_local as IA

ErroIA = IA.ErroIA
Cancelado = IA.Cancelado

# ── modelos de embeddings (versões fixas, SHA-256 conferido) ─────────────────────────────────────────────────────────
MODELOS = {
    "e5-small": {
        "nome": "Rápido — multilingual-e5-small",
        "resumo": "126 MB · bom em português · indexa depressa",
        "arquivo": "multilingual-e5-small-q8_0.gguf",
        "url": "https://huggingface.co/TwinSunsLLC/multilingual-e5-small-gguf/resolve/main/multilingual-e5-small-q8_0.gguf",
        "sha": "e011debc1208e31bf7b6aebee2d9fc8bd2ca11694a77ed66ac9d0c9d0a877c93",
        "tam": 132439008, "dim": 384, "licenca": "MIT",
        "prefixo_texto": "passage: ", "prefixo_consulta": "query: ",
        "max_chars": 1500, "trecho": 600,
        "piso": 0.80, "teto": 0.90,        # cosseno típico de texto sem relação / de texto muito relacionado (medido em português jurídico)
    },
    "qwen3": {
        "nome": "Mais preciso — Qwen3-Embedding-0.6B",
        "resumo": "610 MB · um pouco mais preciso · MUITO mais lento (≈30× mais que o Rápido: só para acervos pequenos)",
        "arquivo": "Qwen3-Embedding-0.6B-Q8_0.gguf",
        "url": "https://huggingface.co/Qwen/Qwen3-Embedding-0.6B-GGUF/resolve/main/Qwen3-Embedding-0.6B-Q8_0.gguf",
        "sha": "06507c7b42688469c4e7298b0a1e16deff06caf291cf0a5b278c308249c3e439",
        "tam": 639150592, "dim": 1024, "licenca": "Apache-2.0",
        "prefixo_texto": "",
        "prefixo_consulta": "Instruct: Given a search query, retrieve passages from documents that are relevant to the query\nQuery: ",
        "max_chars": 3000, "trecho": 700,
        "piso": 0.30, "teto": 0.65,
    },
}
MODELO_PADRAO = "e5-small"
OCIOSO_SEGUNDOS = 120                                  # desliga o servidor de embeddings depois de tanto tempo parado
LOTE = 16                                              # trechos por pedido ao servidor
RRF_K = 60
PESO_PALAVRAS = 1.0                                    # peso dos termos exatos (nomes, números, aspas) na mistura; o significado pesa 1

_PARADAS = set("""a o as os um uma uns umas de do da dos das em no na nos nas por para com sem sob sobre entre e ou que se ao aos à às
ser são foi era como mais menos muito já não sim isso isto esse essa este esta aquele aquela seu sua seus suas meu minha nosso nossa
qual quais quando onde quem cujo cuja pelo pela pelos pelas até após ante desde há tem têm ter""".split())


# ══════════════════════════════════════════════════════════════════════════════
#  Instalar / localizar o modelo
# ══════════════════════════════════════════════════════════════════════════════
def pasta_modelos():
    return os.path.join(IA.pasta_ia(), "embeddings")


def localizar_modelo(modelo_id):
    """Caminho do arquivo do modelo se já estiver na pasta (com o tamanho certo), senão None."""
    m = MODELOS.get(modelo_id)
    if not m:
        return None
    p = os.path.join(pasta_modelos(), m["arquivo"])
    return p if os.path.isfile(p) and os.path.getsize(p) == m["tam"] else None


def instalados():
    """Ids dos modelos prontos para uso (e o programa llama-server presente)."""
    if not IA.localizar_exe():
        return []
    return [i for i in MODELOS if localizar_modelo(i)]


def pronto(modelo_id=None):
    return bool(IA.localizar_exe() and localizar_modelo(modelo_id or MODELO_PADRAO))


def instalar_modelo(modelo_id, progresso=None, cancelado=None):
    """Baixa o llama.cpp (se ainda não tem) e o modelo escolhido, conferindo o SHA-256. progresso(fração 0..1, texto)."""
    m = MODELOS[modelo_id]
    pasta = IA.pasta_ia()
    os.makedirs(pasta, exist_ok=True)
    tem_exe = bool(IA.localizar_exe(pasta))
    parte = 0.0 if tem_exe else 0.1                    # o programa é ~25 MB: ~10% do total quando precisa baixar
    if not tem_exe:
        IA.garantir_llama(pasta, lambda fr, txt="": progresso and progresso(parte * fr, txt), cancelado)
    IA._baixar(m["url"], os.path.join(pasta_modelos(), m["arquivo"]), m["sha"], m["tam"], "modelo de significado",
               lambda fr, txt="": progresso and progresso(parte + (1 - parte) * fr, txt), cancelado)
    if progresso:
        progresso(1.0, "Pronto.")
    return localizar_modelo(modelo_id)


def remover_modelo(modelo_id):
    parar_servidor()
    p = localizar_modelo(modelo_id) or os.path.join(pasta_modelos(), MODELOS[modelo_id]["arquivo"])
    if os.path.isfile(p):
        os.remove(p)


# ══════════════════════════════════════════════════════════════════════════════
#  O servidor de embeddings
# ══════════════════════════════════════════════════════════════════════════════
_SERV = {"s": None, "id": None, "timer": None}
_TRAVA = threading.RLock()


def parar_servidor():
    with _TRAVA:
        if _SERV["timer"] is not None:
            _SERV["timer"].cancel()
            _SERV["timer"] = None
        if _SERV["s"] is not None:
            _SERV["s"].parar()
        _SERV["s"], _SERV["id"] = None, None


atexit.register(parar_servidor)


def _agendar_desligar():
    if _SERV["timer"] is not None:
        _SERV["timer"].cancel()
    t = threading.Timer(OCIOSO_SEGUNDOS, parar_servidor)
    t.daemon = True
    t.start()
    _SERV["timer"] = t


def _servidor(modelo_id, progresso=None):
    with _TRAVA:
        s = _SERV["s"]
        if s is None or not s.vivo() or _SERV["id"] != modelo_id:
            parar_servidor()
            exe, arq = IA.localizar_exe(), localizar_modelo(modelo_id)
            if not exe or not arq:
                raise ErroIA("A busca por significado ainda não está instalada.")
            # um trecho por vez, até ~1000 tokens (medido: mais de 1 pedido em paralelo fica MAIS lento: 24 contra 30 trechos/s);
            # prioridade baixa: indexar não deixa o computador lento
            s = IA.Servidor(exe, arq, contexto=2048, extra=["--embeddings", "-b", "2048", "-ub", "1024"], paralelo=1, baixa_prioridade=True)
            s.iniciar(progresso=progresso)
            _SERV["s"], _SERV["id"] = s, modelo_id
        _agendar_desligar()
        return s


class Vetorizador:
    """Transforma textos em vetores normalizados (np.float32, uma linha por texto) usando o modelo local."""

    def __init__(self, modelo_id=None, progresso=None):
        self.id = modelo_id or MODELO_PADRAO
        self.m = MODELOS[self.id]
        self.dim = self.m["dim"]
        self.progresso = progresso

    def preparar(self):
        _servidor(self.id, self.progresso)

    def embed(self, textos, consulta=False):
        pref = self.m["prefixo_consulta"] if consulta else self.m["prefixo_texto"]
        mx = self.m["max_chars"]
        entradas = [pref + (t or "")[:mx] for t in textos]
        saida = []
        for i in range(0, len(entradas), LOTE):
            parte = entradas[i:i + LOTE]
            with _TRAVA:
                s = _servidor(self.id, self.progresso)
                try:
                    saida.extend(s.embeddings(parte))
                except ErroIA:
                    if len(parte) == 1:
                        raise
                    for t in parte:                                    # um pedido recusado não derruba o lote: tenta um a um
                        saida.extend(s.embeddings([t]))
        return normalizar(np.asarray(saida, dtype=np.float32))


def normalizar(M):
    M = np.asarray(M, dtype=np.float32)
    n = np.linalg.norm(M, axis=1, keepdims=True)
    n[n == 0] = 1.0
    return M / n


# um vetorizador de mentira para os testes: `busca_semantica._FABRICA = lambda id, prog: ...`
_FABRICA = None


def criar_vetorizador(modelo_id=None, progresso=None):
    if _FABRICA is not None:
        return _FABRICA(modelo_id, progresso)
    return Vetorizador(modelo_id, progresso)


# ══════════════════════════════════════════════════════════════════════════════
#  Cortar páginas em trechos
# ══════════════════════════════════════════════════════════════════════════════
def normalizar_espacos(texto):
    return " ".join((texto or "").split())


_FIM_DE_FRASE = re.compile(r"(?<=[.!?;:])\s")


def trechos_da_pagina(texto, alvo=650, maximo=8, minimo=40):
    """[(ini, fim)] em cima do texto com espaços normalizados. Corta de preferência no fim de uma frase; no máximo `maximo` trechos."""
    t = normalizar_espacos(texto)
    if len(t) < minimo:
        return []
    if len(t) <= alvo * 1.4:
        return [(0, len(t))]
    alvo = max(alvo, -(-len(t) // maximo))                                 # página enorme: trechos maiores em vez de dezenas deles
    frases = [m.end() for m in _FIM_DE_FRASE.finditer(t)]
    cortes, ini = [], 0
    while ini < len(t):
        lim = ini + alvo
        if lim >= len(t):
            fim = len(t)
        else:
            cand = [c for c in frases if ini + alvo * 0.5 <= c <= lim]
            fim = cand[-1] if cand else (t.rfind(" ", ini + int(alvo * 0.5), lim) + 1 or lim)
        cortes.append((ini, fim))
        ini = fim
    if len(cortes) > 1 and cortes[-1][1] - cortes[-1][0] < minimo:         # sobra minúscula: cola no anterior
        (a, _), (_, f) = cortes[-2], cortes[-1]
        cortes[-2:] = [(a, f)]
    return cortes


# ══════════════════════════════════════════════════════════════════════════════
#  Vetorizar o índice (só o que mudou)
# ══════════════════════════════════════════════════════════════════════════════
def pendentes(con, modelo_id):
    return con.execute(
        "SELECT a.id, a.caminho, a.tam, a.mtime FROM arquivos a LEFT JOIN vetor_arquivos v ON v.arquivo_id = a.id "
        "WHERE v.arquivo_id IS NULL OR v.modelo != ? OR v.tam != a.tam OR ABS(v.mtime - a.mtime) >= 1 ORDER BY a.id", (modelo_id,)).fetchall()


def estado(con, modelo_id=None):
    """{'arquivos', 'prontos', 'trechos', 'paginas'}: quanto do índice já tem vetores do modelo."""
    modelo_id = modelo_id or MODELO_PADRAO
    arquivos = con.execute("SELECT COUNT(*) FROM arquivos").fetchone()[0]
    falta = len(pendentes(con, modelo_id))
    trechos, paginas = con.execute(
        "SELECT COUNT(*), COUNT(DISTINCT v.arquivo_id || ':' || v.pagina) FROM vetores v JOIN vetor_arquivos f ON f.arquivo_id = v.arquivo_id "
        "WHERE f.modelo = ?", (modelo_id,)).fetchone()
    return {"arquivos": arquivos, "prontos": arquivos - falta, "trechos": trechos, "paginas": paginas}


def vetorizar(con, vet, log=lambda m: None, cancelado=lambda: False, progresso=lambda i, n: None):
    """Cria os vetores dos arquivos do índice que ainda não têm (ou que mudaram). Cada arquivo é gravado inteiro ou nada.
    Devolve {'arquivos', 'trechos', 'sem_texto', 'restantes'}."""
    with con:
        con.execute("DELETE FROM vetores WHERE arquivo_id NOT IN (SELECT id FROM arquivos)")
        con.execute("DELETE FROM vetor_arquivos WHERE arquivo_id NOT IN (SELECT id FROM arquivos)")
    lista = pendentes(con, vet.id)
    res = {"arquivos": 0, "trechos": 0, "sem_texto": 0, "restantes": len(lista)}
    alvo = vet.m["trecho"] if hasattr(vet, "m") else 650
    for i, (aid, cam, tam, mtime) in enumerate(lista, 1):
        if cancelado():
            log("⏹ Cancelado — o que já foi feito fica guardado.")
            break
        progresso(i, len(lista))
        paginas = con.execute("SELECT pagina, texto FROM texto_paginas WHERE arquivo_id=? ORDER BY CAST(pagina AS INTEGER)", (aid,)).fetchall()
        meta, textos = [], []
        for pag, txt in paginas:
            t = normalizar_espacos(txt)
            for ini, fim in trechos_da_pagina(t, alvo):
                meta.append((int(pag), ini, fim))
                textos.append(t[ini:fim])
        vetores = np.zeros((0, vet.dim), dtype=np.float32)
        feitos = []
        parada = False
        for k in range(0, len(textos), LOTE * 2):
            if cancelado():
                parada = True
                break
            feitos.append(vet.embed(textos[k:k + LOTE * 2]))
        if parada:
            log("⏹ Cancelado — o arquivo em andamento não foi gravado; o resto fica guardado.")
            break
        if feitos:
            vetores = np.vstack(feitos)
        with con:
            con.execute("DELETE FROM vetores WHERE arquivo_id=?", (aid,))
            con.executemany("INSERT INTO vetores (arquivo_id, pagina, ini, fim, vec) VALUES (?,?,?,?,?)",
                            [(aid, p, a, f, v.astype(np.float16).tobytes()) for (p, a, f), v in zip(meta, vetores)])
            con.execute("INSERT OR REPLACE INTO vetor_arquivos (arquivo_id, modelo, tam, mtime, trechos, quando) VALUES (?,?,?,?,?,?)",
                        (aid, vet.id, tam, mtime, len(meta), time.time()))
        res["arquivos"] += 1
        res["trechos"] += len(meta)
        res["restantes"] -= 1
        if not meta:
            res["sem_texto"] += 1
    return res


# ══════════════════════════════════════════════════════════════════════════════
#  Pesquisar
# ══════════════════════════════════════════════════════════════════════════════
_CACHE = {"chave": None, "M": None, "meta": None}


def _banco(con):
    return con.execute("PRAGMA database_list").fetchone()[2]


def _carregar(con, modelo_id, dim):
    """Matriz (n × dim, float16) com todos os vetores do modelo e (arquivo_id, pagina, ini, fim) de cada linha. Fica em memória enquanto o
    banco não muda."""
    sql_marca = ("SELECT COUNT(*), COALESCE(MAX(v.id), 0), COALESCE(SUM(v.arquivo_id), 0) FROM vetores v "
                 "JOIN vetor_arquivos f ON f.arquivo_id = v.arquivo_id WHERE f.modelo = ?")
    chave = (_banco(con), modelo_id, con.execute(sql_marca, (modelo_id,)).fetchone())
    if _CACHE["chave"] == chave:
        return _CACHE["M"], _CACHE["meta"]
    n = chave[2][0]
    M = np.zeros((n, dim), dtype=np.float16)
    meta = np.zeros((n, 4), dtype=np.int64)
    i = 0
    for aid, pag, ini, fim, blob in con.execute(
            "SELECT v.arquivo_id, v.pagina, v.ini, v.fim, v.vec FROM vetores v JOIN vetor_arquivos f ON f.arquivo_id = v.arquivo_id "
            "WHERE f.modelo = ? ORDER BY v.id", (modelo_id,)):
        if i >= n:
            break
        M[i] = np.frombuffer(blob, dtype=np.float16, count=dim)
        meta[i] = (aid, pag, ini, fim)
        i += 1
    _CACHE.update(chave=chave, M=M[:i], meta=meta[:i])
    return _CACHE["M"], _CACHE["meta"]


def _pontuar(M, q, bloco=16384):
    pontos = np.empty(len(M), dtype=np.float32)
    for i in range(0, len(M), bloco):
        pontos[i:i + bloco] = M[i:i + bloco].astype(np.float32) @ q
    return pontos


def palavras_da_consulta(texto, maximo=10):
    """Palavras que valem na busca por palavras: sem 'de', 'com', 'para'…, sem repetir."""
    vistas, saida = set(), []
    for p in re.findall(r"\w+", (texto or "").lower(), flags=re.UNICODE):
        if len(p) < 3 or p in _PARADAS or p.isdigit() and len(p) < 4 or p in vistas:
            continue
        vistas.add(p)
        saida.append(p)
    return saida[:maximo]


_PONTUACAO_BORDA = ".,;:!?()[]{}«»“”'"


def termos_exatos(consulta, maximo=6):
    """Pedaços da consulta que merecem busca EXATA: frases entre aspas, números/códigos (3 ou mais dígitos) e nomes próprios (palavra com inicial
    maiúscula que não é a 1ª de uma frase longa). Devolve termos prontos para a busca de texto (já entre aspas). Consulta toda em minúsculas →
    lista vazia: aí só o significado conta. (Testado: misturar TODAS as palavras da consulta piora a ordem das respostas por assunto.)"""
    texto = consulta or ""
    saida = ['"' + m.group(1).replace('"', "").strip() + '"' for m in re.finditer(r'"([^"]{2,})"', texto)]
    palavras = re.sub(r'"[^"]*"', " ", texto).split()
    for i, p in enumerate(palavras):
        limpo = p.strip(_PONTUACAO_BORDA)
        if len(limpo) < 2:
            continue
        codigo = sum(c.isdigit() for c in limpo) >= 3
        nome = (limpo[:1].isupper() and not limpo.isdigit() and len(limpo) >= 3 and limpo.lower() not in _PARADAS
                and (i > 0 or len(palavras) < 4))
        if codigo or nome:
            saida.append('"' + limpo.replace('"', "") + '"')
    return list(dict.fromkeys(saida))[:maximo]


def _trecho_de(con, aid, pagina, ini, fim, largura=260):
    r = con.execute("SELECT texto FROM texto_paginas WHERE arquivo_id=? AND pagina=?", (aid, pagina)).fetchone()
    t = normalizar_espacos(r[0])[ini:fim] if r else ""
    return t if len(t) <= largura else t[:largura].rsplit(" ", 1)[0] + " …"


def buscar(con, vet, consulta, pastas=None, limite=100, misturar=True):
    """Pesquisa por significado. Devolve [{'caminho','pagina','trecho','pontos','origem'}], do mais para o menos relevante.
    `pontos` = parecença (cosseno, 0–1) da melhor passagem da página; `origem` = 'significado', 'palavras' ou 'ambos'."""
    consulta = (consulta or "").strip()
    if not consulta:
        raise ValueError("Escreva o que você procura.")
    prefs = [A._chave(p) for p in (pastas or [])]
    caminhos = dict(con.execute("SELECT id, caminho FROM arquivos").fetchall())

    def dentro(aid):
        c = caminhos.get(int(aid))
        return bool(c) and (not prefs or any(c == p or c.startswith(p + os.sep) for p in prefs))

    # 1) por significado: melhor trecho de cada página
    sem = []                                                                  # [(aid, pagina, ini, fim, pontos)] por página, melhor primeiro
    M, meta = _carregar(con, vet.id, vet.dim)
    if len(M):
        q = vet.embed([consulta], consulta=True)[0]
        pontos = _pontuar(M, q)
        if prefs:
            validos = np.array([dentro(a) for a in np.unique(meta[:, 0])])
            ids = np.unique(meta[:, 0])[validos] if len(validos) else np.array([], dtype=np.int64)
            pontos = np.where(np.isin(meta[:, 0], ids), pontos, -2.0)
        k = min(len(pontos), max(limite * 6, 200))
        topo = np.argpartition(-pontos, k - 1)[:k] if k < len(pontos) else np.arange(len(pontos))
        vistos = set()
        for j in topo[np.argsort(-pontos[topo])]:
            if pontos[j] < -1:
                break
            aid, pag, ini, fim = (int(x) for x in meta[j])
            if (aid, pag) in vistos:
                continue
            vistos.add((aid, pag))
            sem.append((aid, pag, ini, fim, float(pontos[j])))
    # 2) por palavras (OU entre as palavras que importam): segura nomes, números e termos exatos
    pal = []
    if misturar:
        exatos = termos_exatos(consulta)
        if exatos:                                                            # todos os termos exatos na mesma página
            try:
                pal = A.buscar(con, " ".join(exatos), prefixo=False, pastas=pastas, limite=max(limite * 3, 150))
            except Exception:
                pal = []
    # 3) mistura (RRF): quem aparece bem nas duas listas sobe
    ranking = {}
    for r, (aid, pag, ini, fim, pt) in enumerate(sem, 1):
        ranking[(caminhos.get(aid), pag)] = {"s": 1.0 / (RRF_K + r), "sem": (aid, pag, ini, fim, pt), "pal": None}
    for r, a in enumerate(pal, 1):
        chave = (a["caminho"], a["pagina"])
        d = ranking.setdefault(chave, {"s": 0.0, "sem": None, "pal": None})
        d["s"] += PESO_PALAVRAS / (RRF_K + r)
        d["pal"] = a
    saida = []
    for (cam, pag), d in sorted(ranking.items(), key=lambda kv: -kv[1]["s"])[:limite]:
        if d["sem"]:
            aid, pag_, ini, fim, pt = d["sem"]
            trecho, pontos_ = _trecho_de(con, aid, pag_, ini, fim), pt
        else:
            trecho, pontos_ = d["pal"]["trecho"], None
        saida.append({"caminho": cam, "pagina": pag, "trecho": trecho, "pontos": pontos_,
                      "origem": "ambos" if (d["sem"] and d["pal"]) else ("significado" if d["sem"] else "palavras")})
    return saida
