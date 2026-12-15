# -*- coding: utf-8 -*-
"""
ia_local.py — IA PEQUENA E OPCIONAL, que roda no próprio computador (sem enviar nada para a internet).

Serve para duas coisas, sempre com um humano conferindo o resultado:
  • MONTAR CONFIGURAÇÕES a partir de uma descrição: a regra de subpastas de "Criar pastas" e o mapa de pastas de "Enviar para as pastas";
  • DAR UMA SEGUNDA OPINIÃO sobre o tipo de um documento (além do aprendizado local de `aprendizado.py`).

Como funciona: o programa baixa UMA vez (e só se a pessoa pedir) o llama.cpp (programa que executa modelos de IA, licença MIT) e um
modelo pequeno (Qwen2.5-1.5B-Instruct, licença Apache-2.0, ~1,1 GB), confere o SHA-256 dos dois e os guarda em
%APPDATA%\\CentralPDF\\ia. Para usar, liga o llama-server só neste computador (127.0.0.1, porta aleatória, com senha), faz a pergunta
exigindo resposta em JSON (o modelo é obrigado a seguir o formato) e desliga o servidor depois de alguns minutos parado.
"""
import atexit
import hashlib
import json
import os
import re
import secrets
import socket
import subprocess
import threading
import time
import urllib.error
import urllib.request
import zipfile

# ── o que é baixado (versões fixas, com SHA-256) ─────────────────────────────────────────────────────────────────────
VERSAO_LLAMA = "b12728"
URL_LLAMA = f"https://github.com/ggml-org/llama.cpp/releases/download/{VERSAO_LLAMA}/llama-{VERSAO_LLAMA}-bin-win-cpu-x64.zip"
SHA_LLAMA = "a8ace09d44bb10e2617268c55c3f2db0e0adeedd9c1ba722969920665a3ae698"
TAM_LLAMA = 25230941
NOME_MODELO = "qwen2.5-1.5b-instruct-q4_k_m.gguf"
URL_MODELO = "https://huggingface.co/Qwen/Qwen2.5-1.5B-Instruct-GGUF/resolve/main/" + NOME_MODELO
SHA_MODELO = "6a1a2eb6d15622bf3c96857206351ba97e1af16c30d7a74ee38970e434e9407e"
TAM_MODELO = 1117320736
DESCRICAO = ("llama.cpp (MIT) + Qwen2.5-1.5B-Instruct (Apache-2.0)", "≈ 1,1 GB", "roda só no seu computador")

OCIOSO_SEGUNDOS = 300                       # desliga o servidor depois de tanto tempo sem uso


class Cancelado(Exception):
    pass


class ErroIA(Exception):
    """Falha ao usar a IA (com uma mensagem que a pessoa entende)."""


# ── onde fica ────────────────────────────────────────────────────────────────────────────────────────────────────────
def _base():
    return os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "CentralPDF")


def _arq_cfg():
    return os.path.join(_base(), "ia_config.json")


def _ler_cfg():
    try:
        with open(_arq_cfg(), encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def pasta_padrao():
    return os.path.join(_base(), "ia")


def pasta_ia():
    return os.environ.get("CPDF_IA_PASTA") or _ler_cfg().get("pasta") or pasta_padrao()


def definir_pasta(pasta):
    os.makedirs(_base(), exist_ok=True)
    cfg = _ler_cfg()
    cfg["pasta"] = pasta
    with open(_arq_cfg(), "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False)


def _eh_de_embeddings(caminho):
    """Modelos de embeddings (busca por significado) ficam em pasta/arquivo próprios e NÃO servem para conversar."""
    low = caminho.lower()
    return any(m in low for m in ("embedding", "embed-", "e5-", "bge-", "gte-"))


def localizar_exe(pasta=None):
    """Caminho do llama-server.exe na pasta da IA (ou em subpastas), ou None."""
    pasta = pasta or pasta_ia()
    if os.path.isdir(pasta):
        for raiz, ds, fs in os.walk(pasta):
            if raiz[len(pasta):].count(os.sep) > 3:
                ds[:] = []
                continue
            if "llama-server.exe" in (f.lower() for f in fs):
                return os.path.join(raiz, next(f for f in fs if f.lower() == "llama-server.exe"))
    return None


def localizar(pasta=None):
    """{'exe', 'modelo', 'pasta'} se o llama-server e um modelo .gguf de CONVERSA estão na pasta (ou em subpastas); senão None."""
    pasta = pasta or pasta_ia()
    exe, modelo = None, None
    if os.path.isdir(pasta):
        for raiz, ds, fs in os.walk(pasta):
            if raiz[len(pasta):].count(os.sep) > 3:
                ds[:] = []
                continue
            ds[:] = [d for d in ds if not _eh_de_embeddings(d)]
            for f in fs:
                low = f.lower()
                if low == "llama-server.exe" and exe is None:
                    exe = os.path.join(raiz, f)
                elif low.endswith(".gguf") and "mmproj" not in low and not low.endswith(".part") and not _eh_de_embeddings(low):
                    if modelo is None or "qwen" in low:
                        modelo = os.path.join(raiz, f)
    return {"exe": exe, "modelo": modelo, "pasta": pasta} if (exe and modelo) else None


def instalada():
    return localizar() is not None


def _sha256(caminho, progresso=None, cancelado=None):
    h = hashlib.sha256()
    total = os.path.getsize(caminho) or 1
    lido = 0
    with open(caminho, "rb") as f:
        while True:
            b = f.read(1 << 22)
            if not b:
                break
            h.update(b)
            lido += len(b)
            if cancelado and cancelado():
                raise Cancelado()
            if progresso:
                progresso(lido / total)
    return h.hexdigest()


_PS_BAIXAR = r"""
param($Url, $Dest, [long]$Ja)
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$req = [Net.HttpWebRequest]::Create($Url)
$req.UserAgent = 'Mozilla/5.0 (CentralPDF)'
$req.Timeout = 60000
$req.ReadWriteTimeout = 60000
$px = [Net.WebRequest]::GetSystemWebProxy()
$px.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials
$req.Proxy = $px
if ($Ja -gt 0) { $req.AddRange($Ja) }
$resp = $req.GetResponse()
if ($Ja -gt 0 -and [int]$resp.StatusCode -ne 206) { $Ja = 0 }
$modo = if ($Ja -gt 0) { [IO.FileMode]::Append } else { [IO.FileMode]::Create }
$fs = [IO.File]::Open($Dest, $modo, [IO.FileAccess]::Write)
try {
    $st = $resp.GetResponseStream()
    $buf = New-Object byte[] 1048576
    while (($n = $st.Read($buf, 0, $buf.Length)) -gt 0) { $fs.Write($buf, 0, $n) }
} finally { $fs.Close(); $resp.Close() }
"""


def _baixar_pelo_windows(url, parcial, tamanho, rotulo, progresso=None, cancelado=None):
    """Baixa o que falta de `url` em `parcial` usando o .NET do Windows (proxy do sistema + login do usuário logado)."""
    import tempfile
    ja = os.path.getsize(parcial) if os.path.isfile(parcial) else 0
    if ja >= tamanho:
        return
    ps1 = os.path.join(tempfile.gettempdir(), "cpdf_baixar.ps1")
    with open(ps1, "w", encoding="utf-8-sig") as f:
        f.write(_PS_BAIXAR)
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    p = subprocess.Popen(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", ps1, url, parcial, str(ja)],
                         stdout=subprocess.PIPE, stderr=subprocess.PIPE, creationflags=flags)
    t0, b0 = time.time(), ja
    try:
        while p.poll() is None:
            time.sleep(0.7)
            if cancelado and cancelado():
                p.kill()
                raise Cancelado()
            atual = os.path.getsize(parcial) if os.path.isfile(parcial) else 0
            if progresso:
                vel = max(0, atual - b0) / max(0.5, time.time() - t0)
                falta = (tamanho - atual) / vel if vel > 0 else 0
                progresso(min(0.99, atual / tamanho), f"{rotulo}: {atual / 1048576:,.0f} de {tamanho / 1048576:,.0f} MB"
                          + (f"  ·  faltam ~{int(falta // 60)} min" if falta > 90 else ""))
    finally:
        if p.poll() is None:
            p.kill()
    if p.returncode != 0:
        erro = (p.stderr.read() or b"").decode("utf-8", "replace").strip().splitlines()
        raise ErroIA(erro[0][:200] if erro else f"código {p.returncode}")


def _baixar(url, destino, sha, tamanho, rotulo, progresso=None, cancelado=None):
    """Baixa `url` para `destino` (retoma do ponto onde parou), confere o tamanho e o SHA-256."""
    if os.path.isfile(destino) and os.path.getsize(destino) == tamanho:
        if _sha256(destino) == sha:
            return
        os.remove(destino)
    parcial = destino + ".part"
    os.makedirs(os.path.dirname(destino), exist_ok=True)
    ultimo = None
    for tentativa in range(6):
        ja = os.path.getsize(parcial) if os.path.isfile(parcial) else 0
        if ja > tamanho:
            os.remove(parcial)
            ja = 0
        if ja == tamanho:
            break
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (CentralPDF)", **({"Range": f"bytes={ja}-"} if ja else {})})
            with urllib.request.urlopen(req, timeout=60) as resp:
                if ja and resp.status != 206:
                    ja = 0                                              # o servidor não retomou: recomeça
                with open(parcial, "ab" if ja else "wb") as f:
                    t0, b0 = time.time(), ja
                    while True:
                        bloco = resp.read(1 << 20)
                        if not bloco:
                            break
                        f.write(bloco)
                        ja += len(bloco)
                        if cancelado and cancelado():
                            raise Cancelado()
                        if progresso:
                            vel = (ja - b0) / max(0.5, time.time() - t0)
                            falta = (tamanho - ja) / vel if vel > 0 else 0
                            progresso(min(0.99, ja / tamanho), f"{rotulo}: {ja / 1048576:,.0f} de {tamanho / 1048576:,.0f} MB"
                                      + (f"  ·  faltam ~{int(falta // 60)} min" if falta > 90 else ""))
            if ja >= tamanho:
                break
        except Cancelado:
            raise
        except Exception as e:
            ultimo = e
            msg = str(e)
            if "407" in msg or "Proxy" in msg or "Tunnel" in msg:
                # O proxy da empresa pede o login do Windows (NTLM), que o urllib não sabe enviar: tenta pelo próprio Windows,
                # com o usuário que está logado (nenhuma senha é digitada nem guardada).
                try:
                    _baixar_pelo_windows(url, parcial, tamanho, rotulo, progresso, cancelado)
                    break
                except Cancelado:
                    raise
                except Exception as e2:
                    raise ErroIA("A rede da empresa pediu login no proxy e bloqueou o download (nem com o login do Windows deu). "
                                 f"Baixe os arquivos por outro meio e use “Já tenho os arquivos”. ({e2})") from e
            time.sleep(2 + tentativa * 2)
    if not os.path.isfile(parcial) or os.path.getsize(parcial) != tamanho:
        raise ErroIA(f"Não consegui baixar {rotulo} ({ultimo}). Tente de novo: o download continua de onde parou.")
    if progresso:
        progresso(0.99, f"{rotulo}: conferindo o arquivo…")
    if _sha256(parcial, cancelado=cancelado) != sha:
        os.remove(parcial)
        raise ErroIA(f"O arquivo {rotulo} chegou diferente do esperado (SHA-256). Foi descartado; tente baixar de novo.")
    os.replace(parcial, destino)


def garantir_llama(pasta=None, progresso=None, cancelado=None):
    """Baixa (se preciso) e descompacta o llama.cpp em `pasta`. Devolve o caminho do llama-server.exe.
    Vale para a IA de conversa e para a busca por significado (as duas usam o mesmo programa)."""
    pasta = pasta or pasta_padrao()
    existente = localizar_exe(pasta)
    if existente:
        if progresso:
            progresso(1.0, "programa de IA (llama.cpp) já instalado")
        return existente
    os.makedirs(pasta, exist_ok=True)
    zip_dest = os.path.join(pasta, "baixados", f"llama-{VERSAO_LLAMA}-win-cpu-x64.zip")
    _baixar(URL_LLAMA, zip_dest, SHA_LLAMA, TAM_LLAMA, "programa de IA (llama.cpp)", progresso, cancelado)
    destino_llama = os.path.join(pasta, "llama")
    os.makedirs(destino_llama, exist_ok=True)
    base = os.path.realpath(destino_llama)
    with zipfile.ZipFile(zip_dest) as z:
        for m in z.infolist():
            alvo = os.path.realpath(os.path.join(destino_llama, m.filename))
            if not alvo.startswith(base):                           # nunca grava fora da pasta
                continue
            z.extract(m, destino_llama)
    return os.path.join(destino_llama, "llama-server.exe")


def instalar(progresso=None, cancelado=None, pasta=None):
    """Baixa e instala o llama.cpp e o modelo em `pasta` (padrão %APPDATA%\\CentralPDF\\ia). progresso(fração 0..1, texto)."""
    pasta = pasta or pasta_padrao()
    os.makedirs(pasta, exist_ok=True)
    garantir_llama(pasta, lambda fr, txt="": progresso and progresso(0.08 * fr, txt), cancelado)   # o programa é ~8% do total; o modelo, o resto
    _baixar(URL_MODELO, os.path.join(pasta, "modelo", NOME_MODELO), SHA_MODELO, TAM_MODELO, "modelo de IA (Qwen2.5 1.5B)",
            lambda fr, txt="": progresso and progresso(0.08 + 0.92 * fr, txt), cancelado)
    if pasta != pasta_ia():
        definir_pasta(pasta)
    if progresso:
        progresso(1.0, "IA instalada.")
    return localizar(pasta)


def usar_pasta_existente(pasta):
    """“Já tenho os arquivos”: aponta o programa para uma pasta que já tem o llama-server.exe e um .gguf."""
    achou = localizar(pasta)
    if not achou:
        raise ErroIA("Nessa pasta não achei o llama-server.exe e um arquivo de modelo .gguf.")
    definir_pasta(pasta)
    return achou


def remover(pasta=None):
    import shutil
    parar_servidor()
    pasta = pasta or pasta_padrao()
    if os.path.normcase(os.path.abspath(pasta)) != os.path.normcase(os.path.abspath(pasta_padrao())):
        raise ErroIA("Só apago a pasta que o próprio programa instalou.")
    shutil.rmtree(pasta, ignore_errors=True)


# ── o servidor local ─────────────────────────────────────────────────────────────────────────────────────────────────
def _porta_livre():
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


class Servidor:
    def __init__(self, exe, modelo, contexto=4096, extra=None, paralelo=1, baixa_prioridade=False):
        """`extra`: argumentos a mais do llama-server (ex.: ['--embeddings']); `paralelo`: pedidos ao mesmo tempo; `baixa_prioridade`:
        roda atrás dos outros programas (para indexar sem deixar o computador lento)."""
        self.exe, self.modelo, self.contexto = exe, modelo, contexto
        self.extra, self.paralelo, self.baixa_prioridade = list(extra or []), int(paralelo), baixa_prioridade
        self.proc = None
        self.porta = None
        self.token = secrets.token_hex(16)
        self._abridor = urllib.request.build_opener(urllib.request.ProxyHandler({}))   # localhost nunca passa por proxy

    def vivo(self):
        return self.proc is not None and self.proc.poll() is None

    def iniciar(self, espera=240, progresso=None):
        if self.vivo():
            return
        self.porta = _porta_livre()
        log = os.path.join(os.path.dirname(os.path.dirname(self.modelo)) if os.path.basename(os.path.dirname(self.modelo)) == "modelo" else
                           os.path.dirname(self.modelo), "servidor.log")
        try:
            saida = open(log, "wb")
        except OSError:
            saida = subprocess.DEVNULL
        args = [self.exe, "-m", self.modelo, "--host", "127.0.0.1", "--port", str(self.porta), "-c", str(self.contexto), "-np", str(self.paralelo),
                "--api-key", self.token, "--no-webui"] + self.extra
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | (getattr(subprocess, "BELOW_NORMAL_PRIORITY_CLASS", 0) if self.baixa_prioridade else 0)
        try:
            self.proc = subprocess.Popen(args, stdout=saida, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                                         creationflags=flags, cwd=os.path.dirname(self.exe))
        except OSError as e:
            raise ErroIA(f"Não consegui ligar a IA local ({e}). Se o antivírus bloqueou o llama-server.exe, libere-o.") from e
        t0 = time.time()
        while time.time() - t0 < espera:
            if self.proc.poll() is not None:
                raise ErroIA("A IA local fechou ao ligar (veja o arquivo servidor.log na pasta da IA). Pode faltar memória (precisa de ~2 GB livres).")
            try:
                with self._abridor.open(f"http://127.0.0.1:{self.porta}/health", timeout=3) as r:
                    if r.status == 200:
                        return
            except urllib.error.HTTPError:
                pass                                                    # 503 = ainda carregando o modelo
            except Exception:
                pass
            if progresso:
                progresso(f"carregando o modelo de IA… {int(time.time() - t0)}s")
            time.sleep(1)
        self.parar()
        raise ErroIA("A IA local demorou demais para ligar.")

    def parar(self):
        if self.proc is not None:
            try:
                self.proc.terminate()
                self.proc.wait(timeout=8)
            except Exception:
                try:
                    self.proc.kill()
                except Exception:
                    pass
        self.proc = None

    def embeddings(self, textos, timeout=300):
        """Vetores (lista de listas de números) de cada texto, na mesma ordem. O servidor precisa ter sido ligado com --embeddings."""
        corpo = {"model": "local", "input": list(textos)}
        req = urllib.request.Request(f"http://127.0.0.1:{self.porta}/v1/embeddings", data=json.dumps(corpo).encode("utf-8"),
                                     headers={"Content-Type": "application/json", "Authorization": "Bearer " + self.token})
        try:
            with self._abridor.open(req, timeout=timeout) as r:
                dados = json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            detalhe = ""
            try:
                detalhe = e.read().decode("utf-8", "ignore")[:200]
            except Exception:
                pass
            raise ErroIA(f"O modelo de significado recusou o pedido ({e.code}) {detalhe}") from e
        except Exception as e:
            raise ErroIA(f"O modelo de significado não respondeu ({e}).") from e
        try:
            itens = sorted(dados["data"], key=lambda d: d.get("index", 0))
            return [d["embedding"] for d in itens]
        except (KeyError, TypeError) as e:
            raise ErroIA("O modelo de significado devolveu uma resposta inesperada.") from e

    def conversar(self, mensagens, esquema=None, max_tokens=900, temperatura=0.1, timeout=420):
        corpo = {"model": "local", "messages": mensagens, "temperature": temperatura, "max_tokens": max_tokens, "stream": False}
        if esquema:
            corpo["response_format"] = {"type": "json_schema", "json_schema": {"name": "resposta", "strict": True, "schema": esquema}}
        req = urllib.request.Request(f"http://127.0.0.1:{self.porta}/v1/chat/completions", data=json.dumps(corpo).encode("utf-8"),
                                     headers={"Content-Type": "application/json", "Authorization": "Bearer " + self.token})
        try:
            with self._abridor.open(req, timeout=timeout) as r:
                dados = json.loads(r.read().decode("utf-8"))
        except Exception as e:
            raise ErroIA(f"A IA local não respondeu ({e}).") from e
        try:
            texto = dados["choices"][0]["message"]["content"]
        except (KeyError, IndexError, TypeError) as e:
            raise ErroIA("A IA local devolveu uma resposta inesperada.") from e
        if esquema:
            try:
                return json.loads(texto)
            except json.JSONDecodeError as e:
                raise ErroIA("A IA local não devolveu um JSON válido. Tente descrever de outro jeito.") from e
        return texto


_servidor = None
_trava = threading.RLock()
_timer = None


def _agendar_desligar():
    global _timer
    if _timer is not None:
        _timer.cancel()
    _timer = threading.Timer(OCIOSO_SEGUNDOS, parar_servidor)
    _timer.daemon = True
    _timer.start()


def parar_servidor():
    global _servidor, _timer
    with _trava:
        if _timer is not None:
            _timer.cancel()
            _timer = None
        if _servidor is not None:
            _servidor.parar()
            _servidor = None


atexit.register(parar_servidor)


def servidor(progresso=None):
    """Liga (se preciso) e devolve o servidor local compartilhado."""
    global _servidor
    with _trava:
        achou = localizar()
        if not achou:
            raise ErroIA("A IA local não está instalada.")
        if _servidor is None or not _servidor.vivo() or _servidor.modelo != achou["modelo"]:
            if _servidor is not None:
                _servidor.parar()
            _servidor = Servidor(achou["exe"], achou["modelo"])
            _servidor.iniciar(progresso=progresso)
        _agendar_desligar()
        return _servidor


def perguntar(mensagens, esquema=None, progresso=None, **kw):
    """Faz uma pergunta à IA local (ligando-a se preciso). Com `esquema` (JSON Schema) a resposta vem sempre nesse formato."""
    s = servidor(progresso)
    with _trava:
        r = s.conversar(mensagens, esquema, **kw)
        _agendar_desligar()
    return r


# ══════════════════════════════════════════════════════════════════════════════
#  As perguntas do programa
# ══════════════════════════════════════════════════════════════════════════════
_INVALIDOS = re.compile(r'[<>:"\\|?*\x00-\x1f]')


def limpar_caminho(c, profundidade=4):
    """'Petições / Iniciais' → 'Petições/Iniciais' (cada parte com nome válido no Windows; no máximo `profundidade` níveis)."""
    partes = []
    for p in str(c).replace("\\", "/").split("/"):
        p = _INVALIDOS.sub("", p).strip(" .")
        p = re.sub(r"\s+", " ", p)
        if p:
            partes.append(p[:60])
    return "/".join(partes[:profundidade])


def limpar_lista(caminhos, maximo=60):
    """Tira repetidos (sem diferenciar maiúsculas), limpa os nomes e põe a pasta-mãe antes das filhas."""
    vistos, saida = set(), []
    for c in caminhos:
        c = limpar_caminho(c)
        if c and c.lower() not in vistos:
            vistos.add(c.lower())
            saida.append(c)
    return saida[:maximo]


_SISTEMA_REGRA = (
    "Você ajuda escritórios de advocacia, RH e empresas brasileiras a organizar pastas de documentos. "
    "Responda SOMENTE com JSON. O campo 'pastas' é uma lista de subpastas: use '/' para uma subpasta dentro de outra "
    "(ex.: 'Petições/Iniciais'). Use nomes curtos em português, sem os caracteres \\ : * ? \" < > |. "
    "Use {ano} no lugar do ano quando a descrição pedir uma pasta por ano. Não repita pastas e não invente pastas que a descrição não pede. "
    "'nome' é um nome curto para o conjunto; 'maiusculas' é true só se a descrição pedir nomes em MAIÚSCULAS.")
_EXEMPLOS_REGRA = [
    ("Pasta de colaborador com benefícios, contrato de trabalho, documentos pessoais, espelho de ponto, férias e rescisão",
     {"nome": "Colaborador", "maiusculas": False,
      "pastas": ["Benefícios", "Contrato de trabalho", "Documentos pessoais", "Espelho de ponto", "Férias", "Rescisão"]}),
    ("Processo judicial: petições (iniciais e contestações), provas, decisões e financeiro com uma pasta para cada ano",
     {"nome": "Processo judicial", "maiusculas": False,
      "pastas": ["Petições/Iniciais", "Petições/Contestações", "Provas", "Decisões", "Financeiro/{ano}"]}),
]
ESQUEMA_REGRA = {"type": "object", "additionalProperties": False, "required": ["nome", "maiusculas", "pastas"],
                 "properties": {"nome": {"type": "string", "maxLength": 60}, "maiusculas": {"type": "boolean"},
                                "pastas": {"type": "array", "maxItems": 50, "items": {"type": "string", "maxLength": 90}}}}


def regra_de_pastas(descricao, progresso=None):
    """Descrição em português → {'nome', 'maiusculas', 'pastas': [...]} (para a regra de “Criar pastas”)."""
    msgs = [{"role": "system", "content": _SISTEMA_REGRA}]
    for q, r in _EXEMPLOS_REGRA:
        msgs += [{"role": "user", "content": q}, {"role": "assistant", "content": json.dumps(r, ensure_ascii=False)}]
    msgs.append({"role": "user", "content": descricao.strip()})
    r = perguntar(msgs, ESQUEMA_REGRA, progresso=progresso)
    return {"nome": re.sub(r"\s+", " ", str(r.get("nome", ""))).strip() or "Regra com IA", "maiusculas": bool(r.get("maiusculas")),
            "pastas": limpar_lista(r.get("pastas", []))}


_SISTEMA_MAPA = (
    "Você ajuda a montar o MAPA das pastas de uma rede de escritório brasileira. Responda SOMENTE com JSON. "
    "'caminhos' é uma lista de pastas, do topo para baixo, separadas por '/', sem repetir. Onde existe uma pasta para cada pessoa ou cliente, "
    "escreva exatamente {pessoa} nesse nível (uma vez por caminho). Ex.: 'Prontuários/Ativos/{pessoa}/Benefícios'. "
    "'padrao_pessoa' diz como se chama a pasta de cada pessoa: '{nome}', '{codigo} - {nome}' ou '{nome} - {codigo}'. "
    "Não invente pastas que a descrição não cita.")
_EXEMPLOS_MAPA = [
    ("Os prontuários ficam em Prontuários, separados em Ativos e Desligados. Em cada um tem uma pasta por colaborador, com o código e o nome, "
     "e dentro dela Benefícios, Contrato e Férias.",
     {"caminhos": ["Prontuários", "Prontuários/Ativos", "Prontuários/Ativos/{pessoa}", "Prontuários/Ativos/{pessoa}/Benefícios",
                   "Prontuários/Ativos/{pessoa}/Contrato", "Prontuários/Ativos/{pessoa}/Férias", "Prontuários/Desligados",
                   "Prontuários/Desligados/{pessoa}", "Prontuários/Desligados/{pessoa}/Benefícios", "Prontuários/Desligados/{pessoa}/Contrato",
                   "Prontuários/Desligados/{pessoa}/Férias"], "padrao_pessoa": "{codigo} - {nome}"}),
]
ESQUEMA_MAPA = {"type": "object", "additionalProperties": False, "required": ["caminhos", "padrao_pessoa"],
                "properties": {"caminhos": {"type": "array", "maxItems": 80, "items": {"type": "string", "maxLength": 140}},
                               "padrao_pessoa": {"type": "string", "enum": ["{nome}", "{codigo} - {nome}", "{nome} - {codigo}"]}}}


def mapa_de_pastas(descricao, progresso=None):
    """Descrição (ou uma lista/árvore de pastas colada) → {'caminhos': [...], 'padrao_pessoa': '...'}."""
    msgs = [{"role": "system", "content": _SISTEMA_MAPA}]
    for q, r in _EXEMPLOS_MAPA:
        msgs += [{"role": "user", "content": q}, {"role": "assistant", "content": json.dumps(r, ensure_ascii=False)}]
    msgs.append({"role": "user", "content": descricao.strip()})
    r = perguntar(msgs, ESQUEMA_MAPA, progresso=progresso, max_tokens=1400)
    cam = []
    for c in r.get("caminhos", []):
        c = c.replace("{pessoa}", "@@pessoa@@")
        c = limpar_caminho(c, 6)
        cam.append(c.replace("@@pessoa@@", "{pessoa}"))
    cam = [c for c in dict.fromkeys(x for x in cam if x)]
    return {"caminhos": cam[:80], "padrao_pessoa": r.get("padrao_pessoa") or "{nome}"}


def nomes_das_raizes(caminhos):
    """Nomes das pastas principais (1º nível) dos caminhos, sem repetir, na ordem."""
    return list(dict.fromkeys(c.split("/")[0] for c in caminhos if c and c.split("/")[0] != "{pessoa}"))


def arvore_do_mapa(caminhos, padrao_pessoa, pasta_principal=""):
    """Transforma a lista de caminhos em nós do mapa de pastas (mapa_pastas.novo_no): [pasta principal, …].
    `pasta_principal`: se há uma só pasta principal, é o caminho dela na rede; se há várias, é a pasta que contém todas."""
    import mapa_pastas as M
    raizes = {}
    for c in caminhos:
        partes = [p for p in c.split("/") if p]
        if not partes:
            continue
        nivel = None
        pos = raizes
        for i, p in enumerate(partes):
            tipo = "pessoa" if p == "{pessoa}" else "fixa"
            chave = (tipo, p.lower())
            if chave not in pos:
                pos[chave] = (M.novo_no(tipo, nome="" if tipo == "pessoa" else p, padrao=padrao_pessoa if tipo == "pessoa" else "{nome}"), {})
            no, filhos = pos[chave]
            if nivel is not None and no not in nivel["filhos"]:
                nivel["filhos"].append(no)
            nivel, pos = no, filhos
    nos = [v[0] for v in raizes.values()]
    for no in nos:
        if no["tipo"] == "fixa" and pasta_principal:
            no["caminho"] = pasta_principal if len(nos) == 1 else os.path.join(pasta_principal, no["nome"])
    return nos


ESQUEMA_TIPO_BASE = {"type": "object", "additionalProperties": False, "required": ["tipo", "motivo"],
                     "properties": {"tipo": {"type": "string"}, "motivo": {"type": "string", "maxLength": 140}}}


def tipo_do_documento(texto, tipos, progresso=None):
    """Segunda opinião: escolhe, entre os `tipos` conhecidos [(nome, palavras…)], o que melhor descreve o texto — ou 'OUTRO'.
    Devolve {'tipo': nome ou 'OUTRO', 'motivo': str}."""
    nomes = [t[0] for t in tipos]
    esquema = json.loads(json.dumps(ESQUEMA_TIPO_BASE))
    esquema["properties"]["tipo"] = {"type": "string", "enum": nomes + ["OUTRO"]}
    descr = "\n".join(f"- {t[0]}" + (f" (palavras típicas: {', '.join(t[1][:8])})" if len(t) > 1 and t[1] else "") for t in tipos)
    sistema = ("Você classifica documentos de um escritório brasileiro. Escolha o tipo que melhor descreve o documento entre os tipos "
               "conhecidos; se nenhum servir, responda OUTRO. Responda SOMENTE com JSON: {\"tipo\": ..., \"motivo\": frase curta}.")
    usuario = f"Tipos conhecidos:\n{descr}\n\nTexto do documento:\n\"\"\"\n{(texto or '')[:1800]}\n\"\"\""
    r = perguntar([{"role": "system", "content": sistema}, {"role": "user", "content": usuario}], esquema, progresso=progresso,
                  max_tokens=120, temperatura=0.0)
    return {"tipo": r.get("tipo", "OUTRO"), "motivo": str(r.get("motivo", ""))[:160]}
