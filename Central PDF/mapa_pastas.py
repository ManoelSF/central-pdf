# -*- coding: utf-8 -*-
"""MAPA DE PASTAS: onde ficam as pastas da rede (principais, subpastas e a "pasta de cada pessoa") e como achar o dono de um arquivo.

O mapa é uma árvore que a pessoa monta (ou importa de uma pasta que já existe):
    Clientes  [D:\\Documentos\\Clientes]            ← pasta principal (caminho real)
      └─ Ativos                                    ← subpasta fixa
           └─ 👤 pasta de cada pessoa  "{nome}"     ← dentro de Ativos há UMA pasta por pessoa, com o nome da pessoa
                ├─ Benefícios                      ← subpastas que cada pasta de pessoa tem
                └─ Documentos pessoais

Tipos de nó:  "fixa"   = pasta com nome fixo (a principal guarda o caminho; as filhas, só o nome);
              "pessoa" = onde ficam as pastas das pessoas; `padrao` diz como a pasta se chama: {nome}, {codigo} - {nome}…
Este módulo não tem janela: só dados, regras de nome e leitura de pastas (a tela fica em destinos.py).
"""
import difflib
import json
import os
import re
import unicodedata
import uuid

PADROES_PRONTOS = ["{nome}", "{codigo} - {nome}", "{nome} - {codigo}", "{nome} ({codigo})"]
CAMPOS_PADRAO = ("nome", "codigo", "cargo", "admissao")
_STOP = {"DE", "DA", "DO", "DAS", "DOS", "E"}


# ── nomes ──────────────────────────────────────────────────────────────────────
def chave(txt) -> str:
    """MAIÚSCULAS, sem acento, só letras/números separados por espaço."""
    t = unicodedata.normalize("NFD", str(txt))
    t = "".join(c for c in t if unicodedata.category(c) != "Mn").upper()
    return re.sub(r"[^A-Z0-9]+", " ", t).strip()


def palavras(txt) -> list:
    """Palavras do nome sem 'de/da/do/e'."""
    return [p for p in chave(txt).split() if p not in _STOP]


def nome_seguro(nome: str) -> str:
    """Nome válido de pasta/arquivo no Windows."""
    n = re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", str(nome))
    n = re.sub(r"\s+", " ", n).strip().rstrip(". ")
    return n


class _Campos(dict):
    def __missing__(self, k):
        return ""


def preencher(padrao: str, pessoa: dict) -> str:
    """'{codigo} - {nome}' + pessoa → '1234 - Maria da Silva' (campo que falta fica vazio)."""
    valores = _Campos({k: str(pessoa.get(k, "") or "") for k in CAMPOS_PADRAO})
    try:
        texto = (padrao or "{nome}").format_map(valores)
    except (KeyError, ValueError, IndexError):
        texto = "{nome}".format_map(valores)
    texto = re.sub(r"\(\s*\)", "", texto)                                   # "(  )" quando o campo estava vazio
    texto = re.sub(r"^\s*[-–]\s*|\s*[-–]\s*$", "", texto)                    # "- nome" / "nome -"
    return nome_seguro(texto)


def padrao_valido(padrao: str):
    """None se estiver ok; senão, o motivo."""
    if "{nome}" not in (padrao or ""):
        return "O padrão precisa ter {nome}."
    resto = re.sub(r"\{(\w+)\}", lambda m: "" if m.group(1) in CAMPOS_PADRAO else "\0", padrao)
    if "\0" in resto:
        return "Campos permitidos: {nome}, {codigo}, {cargo}, {admissao}."
    try:
        preencher(padrao, {"nome": "X", "codigo": "1"})
    except Exception as e:
        return str(e)
    return None


def _regex_do_padrao(padrao: str):
    partes = re.split(r"(\{\w+\})", padrao)
    rx = ""
    for p in partes:
        m = re.fullmatch(r"\{(\w+)\}", p)
        if m and m.group(1) in CAMPOS_PADRAO:
            rx += f"(?P<{m.group(1)}>.+?)"
        else:
            rx += re.escape(p).replace(r"\ ", r"\s*")
    return re.compile("^" + rx + "$", re.I)


def extrair(padrao: str, nome_pasta: str) -> dict:
    """'1234 - Maria da Silva' com '{codigo} - {nome}' → {'nome': 'Maria da Silva', 'codigo': '1234'}.
    Se a pasta não segue o padrão, vale o nome inteiro da pasta como nome."""
    try:
        m = _regex_do_padrao(padrao).match(nome_pasta.strip())
    except re.error:
        m = None
    if m and m.group("nome").strip():
        return {k: (v or "").strip() for k, v in m.groupdict().items()}
    return {"nome": nome_pasta.strip(), "codigo": ""}


def padrao_inferido(nomes_de_pastas) -> str:
    """Olha nomes de pastas de pessoas e diz qual padrão elas seguem."""
    nomes = [n for n in nomes_de_pastas if n.strip()]
    if not nomes:
        return "{nome}"
    total = len(nomes)
    contagem = {
        "{codigo} - {nome}": sum(bool(re.match(r"^\d[\w.\-/]*\s*[-–]\s*\S", n)) for n in nomes),
        "{nome} - {codigo}": sum(bool(re.match(r"^\D.*\s[-–]\s*\d[\w.\-/]*$", n)) for n in nomes),
        "{nome} ({codigo})": sum(bool(re.match(r"^.+\(\s*[\w.\-/]+\s*\)$", n)) for n in nomes),
    }
    melhor = max(contagem, key=contagem.get)
    return melhor if contagem[melhor] >= max(2, 0.6 * total) else "{nome}"


# ── o mapa (árvore) ────────────────────────────────────────────────────────────
def novo_no(tipo: str, nome: str = "", caminho: str = "", padrao: str = "{nome}") -> dict:
    return {"id": uuid.uuid4().hex[:8], "tipo": tipo, "nome": nome, "caminho": caminho,
            "padrao": padrao, "filhos": []}


def mapa_vazio() -> dict:
    return {"versao": 1, "raizes": []}


def arquivo_mapa() -> str:
    try:
        import cpdf_caminhos as cam
        return os.path.join(os.path.dirname(os.path.abspath(cam.arquivo_caminhos())), "mapa_pastas.json")
    except Exception:
        return os.path.join(os.path.expanduser("~"), "mapa_pastas.json")


def carregar_mapa(caminho: str = None) -> dict:
    try:
        with open(caminho or arquivo_mapa(), "r", encoding="utf-8-sig") as f:
            m = json.load(f)
        if isinstance(m, dict) and isinstance(m.get("raizes"), list):
            return m
    except Exception:
        pass
    return mapa_vazio()


def salvar_mapa(m: dict, caminho: str = None) -> bool:
    destino = caminho or arquivo_mapa()
    try:
        os.makedirs(os.path.dirname(os.path.abspath(destino)), exist_ok=True)
        tmp = destino + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(m, f, indent=2, ensure_ascii=False)
        os.replace(tmp, destino)
        return True
    except Exception:
        return False


def percorrer(mapa: dict):
    """Gera (cadeia) para cada nó do mapa: a lista de nós da pasta principal até ele."""
    def desce(no, acima):
        cadeia = acima + [no]
        yield cadeia
        for f in no.get("filhos", []):
            yield from desce(f, cadeia)
    for raiz in mapa.get("raizes", []):
        yield from desce(raiz, [])


def rotulo_no(no: dict) -> str:
    if no["tipo"] == "pessoa":
        return f"👤 pasta de cada pessoa ({no.get('padrao') or '{nome}'})"
    return no.get("nome") or os.path.basename((no.get("caminho") or "").rstrip("/\\")) or "(sem nome)"


def indice_pessoa(cadeia: list):
    """Posição do 1º nó 'pessoa' da cadeia (ou None)."""
    return next((i for i, n in enumerate(cadeia) if n["tipo"] == "pessoa"), None)


def destinos(mapa: dict) -> list:
    """Lugares para onde dá para enviar: todo nó do mapa. [{'id','rotulo','cadeia','pessoa'(bool)}]"""
    saida = []
    for cadeia in percorrer(mapa):
        alvo = cadeia[-1]
        if alvo["tipo"] == "pessoa" and len(cadeia) == 1:
            continue
        rot = "  ›  ".join(rotulo_no(n) for n in cadeia)
        saida.append({"id": alvo["id"], "rotulo": rot, "cadeia": cadeia, "pessoa": indice_pessoa(cadeia) is not None})
    return saida


def _nome_pasta_do_no(no: dict) -> str:
    return nome_seguro(no.get("nome", ""))


def pasta_base(cadeia: list, ate: int) -> str:
    """Caminho da pasta que contém o nó cadeia[ate] (usa só nós 'fixa' antes dele)."""
    raiz = cadeia[0]
    caminho = (raiz.get("caminho") or "").strip()
    for no in cadeia[1:ate]:
        if no["tipo"] == "fixa":
            caminho = os.path.join(caminho, _nome_pasta_do_no(no))
    return caminho


def _radical(k: str) -> str:
    return " ".join(p[:-1] if len(p) > 4 and p.endswith("S") else p for p in k.split())


def achar_subpasta(base: str, nome: str) -> str:
    """Subpasta de `base` que corresponde a `nome` ignorando maiúsculas/acentos/plural; '' se não achar."""
    if not os.path.isdir(base):
        return ""
    alvo = _radical(chave(nome))
    try:
        itens = sorted(d for d in os.listdir(base) if os.path.isdir(os.path.join(base, d)))
    except OSError:
        return ""
    for d in itens:
        if _radical(chave(d)) == alvo:
            return os.path.join(base, d)
    return ""


def _pasta_filha(base: str, nome: str):
    """(caminho, existe?) da subpasta `nome` dentro de `base`, reaproveitando a que já existe (mesmo escrita parecida)."""
    achada = achar_subpasta(base, nome)
    return (achada, True) if achada else (os.path.join(base, nome_seguro(nome)), False)


def descendentes_fixos(no: dict) -> list:
    """Caminhos relativos (listas de nomes) de todas as subpastas 'fixa' abaixo do nó (para criar o modelo de uma pasta nova)."""
    saida = []

    def desce(n, prefixo):
        for f in n.get("filhos", []):
            if f["tipo"] == "fixa":
                atual = prefixo + [_nome_pasta_do_no(f)]
                saida.append(atual)
                desce(f, atual)
    desce(no, [])
    return saida


def achar_pasta_da_pessoa(base: str, padrao: str, pessoa: dict) -> str:
    """Pasta já existente em `base` que é desta pessoa (mesmo nome, ou mesmo código), ou ''."""
    if not os.path.isdir(base):
        return ""
    alvo_nome = chave(pessoa.get("nome", ""))
    alvo_cod = chave(pessoa.get("codigo", ""))
    for d in sorted(os.listdir(base)):
        if not os.path.isdir(os.path.join(base, d)):
            continue
        ex = extrair(padrao, d)
        if chave(ex["nome"]) == alvo_nome or (alvo_cod and chave(ex.get("codigo", "")) == alvo_cod):
            return os.path.join(base, d)
    return ""


def criar_pasta_da_pessoa(cadeia: list, i_pessoa: int, pessoa: dict) -> str:
    """Cria a pasta da pessoa (com o nome do padrão) e todas as subpastas do modelo. Devolve o caminho dela."""
    base = pasta_base(cadeia, i_pessoa)
    no = cadeia[i_pessoa]
    existente = achar_pasta_da_pessoa(base, no.get("padrao") or "{nome}", pessoa)
    pasta = existente or os.path.join(base, preencher(no.get("padrao") or "{nome}", pessoa))
    os.makedirs(pasta, exist_ok=True)
    for rel in descendentes_fixos(no):
        os.makedirs(os.path.join(pasta, *rel), exist_ok=True)
    return pasta


# ── achar o dono de um arquivo ─────────────────────────────────────────────────
def candidatos_de_pastas(base: str, padrao: str) -> list:
    """Pessoas que JÁ têm pasta em `base`: [{'nome','codigo','pasta','fonte':'pasta'}]."""
    saida = []
    if not os.path.isdir(base):
        return saida
    for d in sorted(os.listdir(base)):
        caminho = os.path.join(base, d)
        if os.path.isdir(caminho):
            ex = extrair(padrao, d)
            saida.append({"nome": ex["nome"], "codigo": ex.get("codigo", ""), "pasta": caminho, "fonte": "pasta"})
    return saida


def candidatos_do_cadastro(pessoas: list, existentes: list) -> list:
    """Pessoas do cadastro que ainda NÃO têm pasta (para poder criar a pasta delas)."""
    ja = {chave(c["nome"]) for c in existentes} | {chave(c["codigo"]) for c in existentes if c.get("codigo")}
    saida = []
    for p in pessoas:
        if chave(p["nome"]) in ja or (p.get("codigo") and chave(p["codigo"]) in ja):
            continue
        saida.append({"nome": p["nome"], "codigo": p.get("codigo", ""), "pasta": "", "fonte": "cadastro", "pessoa": p})
    return saida


def _palavra_presente(p: str, palavras_arq: set) -> bool:
    if p in palavras_arq:
        return True
    if len(p) >= 6:                                                          # pequeno erro de digitação
        return any(abs(len(w) - len(p)) <= 1 and difflib.SequenceMatcher(None, p, w).ratio() >= 0.88 for w in palavras_arq)
    return False


def identificar(nome_arquivo: str, candidatos: list):
    """Dono do arquivo pelo nome dele: devolve (candidato|None, nivel, motivo).
    nivel: 'certo' (todas as palavras do nome, ou o código, estão no nome do arquivo) | 'duvidoso' (só uma palavra rara) | ''.
    Nunca escolhe quando há empate entre pessoas diferentes."""
    stem = os.path.splitext(os.path.basename(nome_arquivo))[0]
    ck = chave(stem)
    tokens_arq = {p for p in ck.split() if p not in _STOP}
    freq = {}
    for c in candidatos:
        for p in set(palavras(c["nome"])):
            freq[p] = freq.get(p, 0) + 1
    certos, duvidosos, parciais = [], [], []
    for c in candidatos:
        toks = palavras(c["nome"])
        if not toks:
            continue
        cod = chave(c.get("codigo", ""))
        if cod and len(cod.replace(" ", "")) >= 3 and re.search(rf"(?<![A-Z0-9]){re.escape(cod)}(?![A-Z0-9])", ck):
            certos.append((2, len(toks), c))
            continue
        achou = [t for t in toks if _palavra_presente(t, tokens_arq)]
        exatos = sum(1 for t in toks if t in tokens_arq)
        if len(achou) == len(toks):
            if len(toks) >= 2 or (len(toks[0]) >= 5 and freq.get(toks[0], 0) == 1):
                # nome IGUAL ao do arquivo vale mais que nome só PARECIDO (KUBLICKAS x KUBLIKAS): evita um empate falso
                certos.append((1.5 if exatos == len(toks) else 1, len(toks), c))
            else:
                duvidosos.append((len(achou), len(toks), c))
        elif len(achou) == 1 and len(toks) >= 2 and len(achou[0]) >= 5 and freq.get(achou[0], 0) == 1:
            duvidosos.append((1, len(toks), c))
        elif achou:
            parciais.append((len(achou) / len(toks), c))

    def unicos(lista):
        vistos, saida = set(), []
        for item in lista:
            k = chave(item[-1]["nome"])
            if k not in vistos:
                vistos.add(k)
                saida.append(item)
        return saida
    certos = unicos(sorted(certos, key=lambda x: (-x[0], -x[1], 0 if x[2]["fonte"] == "pasta" else 1)))
    if certos:
        topo = certos[0]
        empatados = [x for x in certos[1:] if (x[0], x[1]) == (topo[0], topo[1])]
        if empatados:
            nomes = ", ".join(x[2]["nome"] for x in [topo] + empatados[:2])
            return None, "", f"ficou em dúvida entre: {nomes}"
        return topo[2], "certo", ""
    duvidosos = unicos(sorted(duvidosos, key=lambda x: (-x[0], -x[1])))
    if len(duvidosos) == 1:
        palavra = next(t for t in palavras(duvidosos[0][2]["nome"]) if t in tokens_arq)
        return duvidosos[0][2], "duvidoso", f"só a palavra “{palavra}” do nome bate"
    if len(duvidosos) > 1:
        return None, "", "ficou em dúvida entre: " + ", ".join(x[2]["nome"] for x in duvidosos[:3])
    if parciais:
        parciais.sort(key=lambda x: -x[0])
        return None, "", "o nome do arquivo só tem parte do nome de: " + ", ".join(x[1]["nome"] for x in parciais[:3]) + ". Renomeie com o nome completo"
    return None, "", "não achei nome de nenhuma pessoa (das pastas e do cadastro) no nome do arquivo"


def planejar_destino(cadeia: list, candidato: dict, criar_pessoa: bool, criar_sub: bool):
    """Pasta final para o arquivo de `candidato` seguindo `cadeia`. Não cria nada.
    Devolve (pasta, [o que será criado], motivo_se_nao_der)."""
    i = indice_pessoa(cadeia)
    criar = []
    if i is None:
        atual = (cadeia[0].get("caminho") or "").strip()
        if not os.path.isdir(atual):
            return None, [], f"não achei a pasta principal: {atual}"
        passos = cadeia[1:]
    else:
        base = pasta_base(cadeia, i)
        if not os.path.isdir(base):
            return None, [], f"não achei a pasta onde ficam as pessoas: {base}"
        if candidato.get("pasta"):
            atual = candidato["pasta"]
        else:
            if not criar_pessoa:
                return None, [], f"{candidato['nome']} ainda não tem pasta (e “criar a pasta da pessoa” está desligado)"
            atual = os.path.join(base, preencher(cadeia[i].get("padrao") or "{nome}", candidato.get("pessoa") or candidato))
            criar.append(f"pasta de {candidato['nome']}")
        passos = cadeia[i + 1:]
    for no in passos:
        if no["tipo"] != "fixa":
            continue
        filha, existe = _pasta_filha(atual, _nome_pasta_do_no(no))
        if not existe:
            if not criar_sub:
                return None, [], f"não existe a subpasta “{no['nome']}” em {atual} (e “criar subpastas” está desligado)"
            criar.append(f"subpasta {no['nome']}")
        atual = filha
    return atual, criar, ""


# ── importar de uma pasta que já existe ────────────────────────────────────────
def _subpastas(pasta: str) -> list:
    try:
        return sorted(d for d in os.listdir(pasta) if os.path.isdir(os.path.join(pasta, d)) and not d.startswith((".", "$")))
    except OSError:
        return []


def inferir_modelo(pastas_de_pessoas: list, profundidade: int = 2, minimo: float = 0.3) -> list:
    """Subpastas que as pastas das pessoas têm em comum (aparecem em pelo menos `minimo` delas) → lista de nós 'fixa' (com filhas)."""
    n = len(pastas_de_pessoas)
    if n == 0 or profundidade <= 0:
        return []
    contagem, nomes_ok, caminhos = {}, {}, {}
    for p in pastas_de_pessoas:
        for d in _subpastas(p):
            k = chave(d)
            contagem[k] = contagem.get(k, 0) + 1
            nomes_ok.setdefault(k, d)
            caminhos.setdefault(k, []).append(os.path.join(p, d))
    limite = max(2, round(minimo * n)) if n >= 3 else 1
    saida = []
    for k, qtd in sorted(contagem.items(), key=lambda kv: (-kv[1], kv[0])):
        if qtd >= limite:
            no = novo_no("fixa", nome=nomes_ok[k])
            no["filhos"] = inferir_modelo(caminhos[k], profundidade - 1, 0.5)
            saida.append(no)
    return saida


def importar_da_rede(pasta: str, pessoas_dentro: bool = True) -> dict:
    """Monta um trecho do mapa a partir de uma pasta real.
    pessoas_dentro=True: cada subpasta de `pasta` é de uma pessoa (padrão do nome e subpastas comuns são descobertos).
    Senão: só registra a pasta e as subpastas até 2 níveis, como pastas fixas."""
    raiz = novo_no("fixa", nome=os.path.basename(pasta.rstrip("/\\")) or pasta, caminho=pasta)
    subs = _subpastas(pasta)
    if pessoas_dentro and subs:
        pessoa = novo_no("pessoa", padrao=padrao_inferido(subs))
        amostra = [os.path.join(pasta, d) for d in subs[:60]]
        pessoa["filhos"] = inferir_modelo(amostra)
        raiz["filhos"].append(pessoa)
    else:
        for d in subs[:50]:
            f = novo_no("fixa", nome=d)
            for d2 in _subpastas(os.path.join(pasta, d))[:30]:
                f["filhos"].append(novo_no("fixa", nome=d2))
            raiz["filhos"].append(f)
    return raiz
