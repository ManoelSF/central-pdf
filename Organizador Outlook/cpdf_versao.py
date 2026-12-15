# -*- coding: utf-8 -*-
"""
cpdf_versao.py — número de versão e atualização dos programas.

• Cada programa tem uma constante  VERSAO = "AAAA.MM.DD"  (ou "AAAA.MM.DD.n" se houver mais de uma no dia).
• O empacotador (empacotar_tudo.py) lê essas constantes e grava  versoes.json  ao lado dos ZIPs.
• Por padrão a atualização vem do LINK em LINK_PADRAO (dá para trocar em "Link da atualização…", gravado em
  "link_atualizacao" no cpdf_caminhos). O link pode ser:
    – a página de um repositório do GITHUB (https://github.com/usuario/repo): usa a última "Release", que tem o
      versoes.json e um ZIP por programa como arquivos anexos;
    – um link do GOOGLE DRIVE do pacote completo (Pacote_Colegas_Completo.zip, com "qualquer pessoa com o link");
    – qualquer endereço http(s) de uma pasta que tenha o versoes.json e os ZIPs (servidor próprio, intranet).
  O programa NÃO baixa o pacote inteiro: lê só o versoes.json e, se houver versão nova, só o ZIP do próprio
  programa — e, quando o servidor aceita leitura parcial, só os arquivos que mudaram.
• Se houver uma pasta configurada em "pasta_atualizacao" (cpdf_caminhos) com o versoes.json, ela tem prioridade.
• Se houver versão MAIS NOVA do próprio programa, avisa e (fora do ambiente de desenvolvimento) atualiza:
  troca os arquivos do programa pelos do ZIP, guardando os antigos em  _backup_atualizacao\\<data>\\ , sem tocar
  nas configurações (.json), nos logs nem nas ferramentas pesadas (Tesseract/Poppler).
"""
import json
import os
import re
import shutil
import struct
import threading
import time
import urllib.error
import urllib.request
import tempfile
import zipfile

import cpdf_caminhos as caminhos

def esc(px):
    """Tamanho em pixels ajustado ao zoom do Windows (só os programas com tema_central tratam; nos outros fica como está).
    A importação é feita na hora do uso para não criar importação circular com o tema_central."""
    try:
        from tema_central import esc as _esc
        return _esc(px)
    except Exception:
        return int(px)

ARQ_VERSOES = "versoes.json"
# Pacote_Colegas_Completo.zip no Google Drive ("qualquer pessoa com o link" pode ler)
LINK_PADRAO = "https://drive.google.com/file/d/1iYWe-5afvPUR0VkQJAjPig6ZC8W9Zygc/view?usp=sharing"
# nunca sobrescritos na atualização (pasta/arquivo relativo à pasta do programa, minúsculas)
PRESERVAR_PREFIXOS = ("logs/", "ferramentas/", "poppler/", "_backup_atualizacao/")
PRESERVAR_SUFIXOS = (".json",)          # configurações da pessoa (o padrão novo vem em padrao/)


def chave(v: str):
    nums = [int(x) for x in re.findall(r"\d+", v or "")]
    return tuple(nums + [0] * (4 - len(nums)))


def mais_nova(a: str, b: str) -> bool:
    """a é mais nova que b?"""
    return chave(a) > chave(b)


def eh_desenvolvimento(pasta_programa: str) -> bool:
    """True se ao lado da pasta do programa existe '_comum' (é o PC de desenvolvimento)."""
    return os.path.isdir(os.path.join(os.path.dirname(os.path.abspath(pasta_programa)), "_comum"))


def ler_versoes(pasta: str) -> dict:
    arq = os.path.join(pasta, ARQ_VERSOES)
    with open(arq, "r", encoding="utf-8-sig") as f:
        return json.load(f)


def id_do_link(texto: str) -> str:
    """ID do arquivo a partir de um link do Drive (…/d/ID/view, …?id=ID) ou do próprio ID. '' se não reconhecer."""
    t = (texto or "").strip()
    m = re.search(r"/d/([A-Za-z0-9_-]{15,})", t) or re.search(r"[?&]id=([A-Za-z0-9_-]{15,})", t)
    if m:
        return m.group(1)
    return t if re.fullmatch(r"[A-Za-z0-9_-]{15,}", t) else ""


# Link de atualização de cada programa. Quem não está aqui usa LINK_PADRAO (o pacote do Google Drive).
# Central PDF e Editor PDF são publicados no GitHub (repositório público, última "Release").
LINKS_PADRAO = {
    "Central PDF": "https://github.com/ManoelSF/central-pdf",
    "Renomear Docs": "https://github.com/ManoelSF/central-pdf",
    "Organizador Outlook": "https://github.com/ManoelSF/central-pdf",
    "Editor PDF": "https://github.com/ManoelSF/central-pdf",
}


def link_atualizacao(programa: str = None) -> str:
    """Link escolhido pela pessoa ("Link da atualização…") ou, na falta, o padrão do programa."""
    return caminhos.get("link_atualizacao") or LINKS_PADRAO.get(programa or "", "") or LINK_PADRAO


def base_do_link(link: str) -> str:
    """Se o link NÃO for do Google Drive, devolve o endereço-base (termina em "/") onde estão versoes.json e os ZIPs.
    Repositório do GitHub → a última Release. Devolve '' se for do Drive (ou não for um endereço http)."""
    t = (link or "").strip()
    if not t.lower().startswith(("http://", "https://")):
        return ""
    if re.search(r"(drive|docs)\.google\.com", t, re.I):
        return ""
    m = re.match(r"https?://(?:www\.)?github\.com/([^/\s]+)/([^/\s#?]+)", t, re.I)
    if m:
        repo = re.sub(r"\.git$", "", m.group(2))
        return f"https://github.com/{m.group(1)}/{repo}/releases/latest/download/"
    t = t.split("#")[0].split("?")[0]
    if t.lower().endswith(".json"):
        t = t.rsplit("/", 1)[0]
    return t if t.endswith("/") else t + "/"


class _SemRange(OSError):
    """O servidor respondeu sem suporte a leitura parcial (não adianta tentar de novo)."""


# ── Proxy da empresa que pede login (erro 407): usa o login do próprio Windows ─────────────────────────────────────
def _proxy_do_windows() -> str:
    px = urllib.request.getproxies()
    p = px.get("https") or px.get("http") or ""
    return p if (not p or "://" in p) else "http://" + p


def _erro_de_proxy(e) -> bool:
    t = str(e)
    return "407" in t or "Proxy Authentication" in t or "Tunnel connection failed" in t


def _buscar_com_login_do_windows(url: str, ini=None, fim=None, limite: int = 2_000_000_000):
    """Busca a URL pelo PowerShell com o login do Windows no proxy (o urllib não sabe fazer isso).
    Devolve (bytes, Content-Range). Com ini/fim pede só esse trecho (HTTP Range)."""
    import subprocess
    import tempfile
    if os.name != "nt":
        raise OSError("login automático do proxy só existe no Windows")
    fd, tmp = tempfile.mkstemp(prefix="cpdf_dl_", suffix=".bin")
    os.close(fd)
    script = (
        "$ErrorActionPreference='Stop'; $h=@{'User-Agent'='Mozilla/5.0'}; "
        "if($env:CPDF_RANGE){$h['Range']=$env:CPDF_RANGE}; "
        "$a=@{Uri=$env:CPDF_URL; OutFile=$env:CPDF_OUT; UseBasicParsing=$true; Headers=$h; TimeoutSec=300; PassThru=$true}; "
        "if($env:CPDF_PROXY){$a.Proxy=$env:CPDF_PROXY; $a.ProxyUseDefaultCredentials=$true}; "
        "$r=Invoke-WebRequest @a; Write-Output ('{0}|{1}' -f $r.StatusCode, $r.Headers['Content-Range'])")
    env = dict(os.environ, CPDF_URL=url, CPDF_OUT=tmp, CPDF_PROXY=_proxy_do_windows(),
               CPDF_RANGE=(f"bytes={ini}-{fim}" if ini is not None else ""))
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script], env=env, capture_output=True,
                           text=True, timeout=900, creationflags=0x08000000)
        if r.returncode != 0:
            raise OSError((r.stderr or r.stdout or "falha no PowerShell").strip()[:200])
        status, _, cr = (r.stdout.strip().splitlines() or ["|"])[-1].partition("|")
        if ini is not None and status.strip() != "206":
            raise _SemRange("o servidor não aceitou leitura parcial")
        with open(tmp, "rb") as f:
            return f.read(limite), cr.strip()
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


class RemotoZip:
    """Arquivo 'virtual' (só leitura) que lê um arquivo do Google Drive por pedaços (HTTP Range).
    O zipfile só pede o que precisa; assim não é preciso baixar o pacote inteiro (130 MB)."""
    BLOCO = 512 * 1024

    def __init__(self, url: str):
        self.url = url
        self._pos = 0
        self._cache = {}
        dados, cr = self._pedir(0, 0)
        m = re.search(r"/(\d+)\s*$", cr or "")
        if not m:
            raise OSError("O Google Drive não informou o tamanho do arquivo (o link está aberto para qualquer pessoa?).")
        self.tamanho = int(m.group(1))

    def _pedir(self, ini: int, fim: int):
        ultimo = None
        for tentativa in range(3):
            try:
                req = urllib.request.Request(self.url, headers={"User-Agent": "Mozilla/5.0", "Range": f"bytes={ini}-{fim}"})
                with urllib.request.urlopen(req, timeout=40) as resp:
                    if resp.status != 206:
                        raise _SemRange("o servidor não aceitou leitura parcial")
                    return resp.read(), resp.headers.get("Content-Range", "")
            except _SemRange:
                raise
            except Exception as e:
                ultimo = e
                if _erro_de_proxy(e):                      # proxy pedindo login: usa o login do Windows
                    return _buscar_com_login_do_windows(self.url, ini, fim)
                time.sleep(1 + tentativa)
        raise OSError(f"Falha ao falar com o servidor de atualização: {ultimo}")

    def _bloco(self, i: int) -> bytes:
        b = self._cache.get(i)
        if b is None:
            ini = i * self.BLOCO
            b, _cr = self._pedir(ini, min(self.tamanho, ini + self.BLOCO) - 1)
            if len(self._cache) >= 16:
                self._cache.pop(next(iter(self._cache)))
            self._cache[i] = b
        return b

    def seekable(self):
        return True

    def readable(self):
        return True

    def tell(self):
        return self._pos

    def seek(self, off, whence=0):
        self._pos = {0: off, 1: self._pos + off, 2: self.tamanho + off}[whence]
        self._pos = max(0, self._pos)
        return self._pos

    def read(self, n=-1):
        if n is None or n < 0:
            n = self.tamanho - self._pos
        fim = min(self.tamanho, self._pos + n)
        saida = []
        while self._pos < fim:
            i, desl = divmod(self._pos, self.BLOCO)
            pedaco = self._bloco(i)[desl:desl + (fim - self._pos)]
            if not pedaco:
                break
            saida.append(pedaco)
            self._pos += len(pedaco)
        return b"".join(saida)

    def close(self):
        self._cache.clear()


class _Fatia:
    """Trecho [ini, ini+tam) de outro arquivo, como se fosse um arquivo só (para abrir o ZIP de dentro do ZIP)."""

    def __init__(self, base, ini: int, tam: int):
        self.base, self.ini, self.tam, self._pos = base, ini, tam, 0

    def seekable(self):
        return True

    def readable(self):
        return True

    def tell(self):
        return self._pos

    def seek(self, off, whence=0):
        self._pos = max(0, {0: off, 1: self._pos + off, 2: self.tam + off}[whence])
        return self._pos

    def read(self, n=-1):
        if n is None or n < 0 or self._pos + n > self.tam:
            n = max(0, self.tam - self._pos)
        self.base.seek(self.ini + self._pos)
        d = self.base.read(n)
        self._pos += len(d)
        return d

    def close(self):
        pass


def _url_drive(link: str) -> str:
    fid = id_do_link(link)
    if not fid:
        raise ValueError("link do Google Drive não reconhecido")
    return f"https://drive.usercontent.google.com/download?id={fid}&export=download&confirm=t"


def _baixar(url: str, limite: int = 5_000_000) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    try:
        with urllib.request.urlopen(req, timeout=40) as resp:
            return resp.read(limite)
    except Exception as e:
        if _erro_de_proxy(e):                              # proxy pedindo login: usa o login do Windows
            return _buscar_com_login_do_windows(url, limite=limite)[0]
        raise


def verificar_base(programa: str, versao_atual: str, base: str) -> dict:
    """Pasta na web (GitHub Release ou servidor próprio) com versoes.json + um ZIP por programa."""
    r = {"disponivel": False, "nova": "", "zip": None, "erro": None, "drive": None}
    try:
        dados = json.loads(_baixar(base + ARQ_VERSOES).decode("utf-8-sig"))
    except urllib.error.HTTPError as e:
        r["erro"] = ("Ainda não há nenhuma versão publicada nesse endereço." if e.code == 404 else f"O servidor respondeu {e.code}.")
        return r
    info = dados.get("programas", {}).get(programa)
    if not info or not info.get("zip"):
        r["erro"] = f"{programa} não consta no {ARQ_VERSOES} publicado."
        return r
    r["nova"] = info.get("versao", "")
    r["drive"] = {"url": base + info["zip"], "interno": None}          # o próprio ZIP do programa
    r["disponivel"] = mais_nova(r["nova"], versao_atual)
    return r


def verificar_drive(programa: str, versao_atual: str, link: str = None) -> dict:
    """Consulta a fonte de atualização (GitHub, servidor ou pacote do Google Drive). Lê só o versoes.json.
    Mesmo formato de verificar(), com 'drive' preenchido."""
    link = link or link_atualizacao(programa)
    base = base_do_link(link)
    if base:
        return verificar_base(programa, versao_atual, base)
    r = {"disponivel": False, "nova": "", "zip": None, "erro": None, "drive": None}
    url = _url_drive(link)
    z = zipfile.ZipFile(RemotoZip(url))
    nomes = z.namelist()
    jv = next((n for n in nomes if n.replace("\\", "/").split("/")[-1] == ARQ_VERSOES), None)
    if not jv:
        r["erro"] = f"O pacote do Drive não tem {ARQ_VERSOES}."
        return r
    info = json.loads(z.read(jv).decode("utf-8-sig")).get("programas", {}).get(programa)
    if not info:
        r["erro"] = f"{programa} não consta no pacote do Drive."
        return r
    interno = next((n for n in nomes if n.replace("\\", "/").split("/")[-1] == info.get("zip", "")), None)
    if not interno:
        r["erro"] = f"O ZIP de {programa} não está no pacote do Drive."
        return r
    r["nova"] = info.get("versao", "")
    r["drive"] = {"url": url, "interno": interno}
    r["disponivel"] = mais_nova(r["nova"], versao_atual)
    return r


def _abrir_zip_remoto(drive: dict) -> zipfile.ZipFile:
    """Abre o ZIP do programa: dentro do pacote do Drive (sem baixar tudo) ou direto da URL do ZIP."""
    if not drive.get("interno"):
        try:
            return zipfile.ZipFile(RemotoZip(drive["url"]))                  # leitura parcial, se o servidor aceitar
        except OSError:
            import io
            return zipfile.ZipFile(io.BytesIO(_baixar(drive["url"], 2_000_000_000)))   # senão baixa o ZIP todo
    rz = RemotoZip(drive["url"])
    info = zipfile.ZipFile(rz).getinfo(drive["interno"])
    if info.compress_type == zipfile.ZIP_STORED:
        rz.seek(info.header_offset)
        nlen, elen = struct.unpack("<HH", rz.read(30)[26:30])
        return zipfile.ZipFile(_Fatia(rz, info.header_offset + 30 + nlen + elen, info.file_size))
    import io
    return zipfile.ZipFile(io.BytesIO(zipfile.ZipFile(rz).read(info)))      # comprimido: baixa só esse ZIP


def atualizar(r: dict, pasta_programa: str, log=print) -> list:
    """Aplica a atualização achada por verificar(): do Drive ou da pasta."""
    if r.get("drive"):
        z = _abrir_zip_remoto(r["drive"])
        try:
            return aplicar_atualizacao(z, pasta_programa, log)
        finally:
            z.close()
    return aplicar_atualizacao(r["zip"], pasta_programa, log)


def verificar(programa: str, versao_atual: str, pasta: str = None) -> dict:
    """→ {"disponivel": bool, "nova": str, "zip": caminho|None, "drive": dict|None, "erro": str|None}
    Usa a pasta de atualização (se estiver configurada e válida); senão, o link do Google Drive."""
    pasta = pasta or caminhos.get("pasta_atualizacao")
    if pasta:
        r = verificar_pasta(programa, versao_atual, pasta)
        if not r["erro"]:
            return r
    try:
        return verificar_drive(programa, versao_atual)
    except Exception as e:
        return {"disponivel": False, "nova": "", "zip": None, "drive": None,
                "erro": f"Não consegui consultar a fonte de atualização: {str(e)[:150]}"}


def verificar_pasta(programa: str, versao_atual: str, pasta: str) -> dict:
    """Versão da pasta (pen drive / Drive sincronizado)."""
    r = {"disponivel": False, "nova": "", "zip": None, "drive": None, "erro": None}
    # aceita a pasta do pacote ou a pasta acima (COM_/SEM_Pedidos_de_Papel)
    achado = None
    for cand in (pasta, os.path.join(pasta, "SEM_Pedidos_de_Papel"), os.path.join(pasta, "COM_Pedidos_de_Papel")):
        if os.path.isfile(os.path.join(cand, ARQ_VERSOES)):
            achado = cand
            break
    if not achado:
        r["erro"] = f"Não encontrei {ARQ_VERSOES} em: {pasta}"
        return r
    try:
        dados = ler_versoes(achado)
        info = dados.get("programas", {}).get(programa)
    except Exception as e:
        r["erro"] = f"Não consegui ler {ARQ_VERSOES}: {e}"
        return r
    if not info:
        r["erro"] = f"{programa} não consta no pacote dessa pasta."
        return r
    r["nova"] = info.get("versao", "")
    r["zip"] = os.path.join(achado, info.get("zip", ""))
    r["disponivel"] = mais_nova(r["nova"], versao_atual)
    return r


def aplicar_atualizacao(zip_path: str, pasta_programa: str, log=print) -> list:
    """Extrai o ZIP do programa por cima da pasta, preservando configurações. → lista de arquivos trocados."""
    pasta_programa = os.path.abspath(pasta_programa)
    nome_pasta = os.path.basename(pasta_programa)
    backup = os.path.join(pasta_programa, "_backup_atualizacao", time.strftime("%Y%m%d_%H%M%S"))
    trocados = []
    z = zip_path if isinstance(zip_path, zipfile.ZipFile) else zipfile.ZipFile(zip_path)
    with z:
        for info in z.infolist():
            if info.is_dir():
                continue
            partes = info.filename.replace("\\", "/").split("/", 1)
            rel = partes[1] if len(partes) == 2 else partes[0]          # tira a pasta "Programa/" do ZIP
            baixo = rel.lower()
            if baixo.startswith(PRESERVAR_PREFIXOS) and os.path.exists(os.path.join(pasta_programa, rel)):
                continue
            destino = os.path.join(pasta_programa, rel)
            if baixo.endswith(PRESERVAR_SUFIXOS) and not baixo.startswith("padrao/") and os.path.exists(destino):
                continue
            if os.path.exists(destino):
                with open(destino, "rb") as f:
                    igual = f.read() == z.read(info)
                if igual:
                    continue
                os.makedirs(os.path.dirname(os.path.join(backup, rel)), exist_ok=True)
                shutil.copy2(destino, os.path.join(backup, rel))
            os.makedirs(os.path.dirname(destino), exist_ok=True)
            with open(destino, "wb") as f:
                f.write(z.read(info))
            trocados.append(rel)
            log(f"  ✓ {rel}")
    return trocados


def verificar_em_segundo_plano(master, programa: str, versao: str, quando_pronto):
    """Checa sem travar a tela; chama quando_pronto(resultado) na thread principal SÓ se houver versão nova."""
    def _rodar():
        try:
            r = verificar(programa, versao)
        except Exception:
            return
        if r.get("disponivel"):
            try:
                master.after(0, lambda: quando_pronto(r))
            except Exception:
                pass
    threading.Thread(target=_rodar, daemon=True).start()


def dialogo_sobre(master, programa: str, versao: str, pasta_programa: str = None):
    import tkinter as tk
    from tkinter import ttk, messagebox
    import cpdf_logs

    pasta_programa = pasta_programa or os.getcwd()
    dev = eh_desenvolvimento(pasta_programa)
    win = tk.Toplevel(master)
    win.title(f"Sobre — {programa}")
    win.transient(master)
    win.geometry(f"{esc(760)}x{esc(420)}")
    f = ttk.Frame(win, padding=14)
    f.pack(fill="both", expand=True)
    ttk.Label(f, text=programa, font=("Segoe UI", 15, "bold")).pack(anchor="w")
    ttk.Label(f, text=f"Versão {versao}", font=("Segoe UI", 11)).pack(anchor="w", pady=(0, 8))
    for rot, val in (("Pasta do programa", pasta_programa), ("Arquivo de caminhos", caminhos.arquivo_caminhos()),
                     ("Logs (últimas 3 operações)", cpdf_logs.pasta_logs()),
                     ("Atualização", ("pasta " + caminhos.get("pasta_atualizacao")) if caminhos.get("pasta_atualizacao") else ("GitHub" if "github.com" in link_atualizacao(programa).lower() else "Google Drive" if "google.com" in link_atualizacao(programa).lower() else "link: " + link_atualizacao(programa)[:70]))):
        ttk.Label(f, text=f"{rot}: {val}", wraplength=esc(600), justify="left", foreground="#4b5563").pack(anchor="w", pady=1)
    if dev:
        ttk.Label(f, text="\nAmbiente de DESENVOLVIMENTO (existe a pasta _comum ao lado): este PC é a origem — "
                          "os pacotes são gerados por _ferramentas_empacotar\\empacotar_tudo.py e a atualização "
                          "automática fica desligada aqui.", wraplength=esc(600), justify="left",
                  foreground="#92400e").pack(anchor="w")
    status = tk.StringVar(value="")
    ttk.Label(f, textvariable=status, wraplength=esc(600), justify="left").pack(anchor="w", pady=10)
    barra = ttk.Frame(f)
    barra.pack(side="bottom", fill="x")
    linha1 = ttk.Frame(barra)                       # os botões ficam em duas linhas: nenhum é cortado
    linha1.pack(fill="x")
    linha2 = ttk.Frame(barra)
    linha2.pack(fill="x", pady=(6, 0))
    btn_atualizar = ttk.Button(linha1, text="⬇ Atualizar agora", state="disabled")

    def _procurar():
        status.set("Consultando a fonte de atualização…")

        def _t():
            r = verificar(programa, versao)

            def _fim():
                if r["erro"]:
                    status.set("ℹ " + r["erro"])
                elif r["disponivel"]:
                    status.set(f"⬆ Versão {r['nova']} disponível (você tem {versao}).")
                    if not dev:
                        btn_atualizar.config(state="normal", command=lambda: _atualizar(r))
                else:
                    status.set(f"✔ Você está na versão mais nova ({versao}).")
            try:
                win.after(0, _fim)
            except Exception:
                pass
        threading.Thread(target=_t, daemon=True).start()

    def _atualizar(r):
        if not messagebox.askyesno("Atualizar", f"Atualizar {programa} para a versão {r['nova']}?\n\n"
                                   "Os arquivos antigos ficam em _backup_atualizacao\\ e as suas configurações "
                                   "não são alteradas. Depois, feche e abra o programa.", parent=win):
            return
        status.set("Baixando a atualização…")
        btn_atualizar.config(state="disabled")

        def _t():
            try:
                trocados = atualizar(r, pasta_programa, log=lambda *_: None)
                msg, erro = f"✔ {len(trocados)} arquivo(s) atualizado(s). FECHE E ABRA o programa de novo.", None
            except Exception as e:
                msg, erro = "", e

            def _fim():
                if erro:
                    status.set("")
                    btn_atualizar.config(state="normal")
                    messagebox.showerror("Atualizar", f"Não consegui atualizar:\n{erro}", parent=win)
                else:
                    status.set(msg)
            try:
                win.after(0, _fim)
            except Exception:
                pass
        threading.Thread(target=_t, daemon=True).start()

    def _mudar_link():
        from tkinter import simpledialog
        atual = link_atualizacao(programa)
        novo = simpledialog.askstring("Link da atualização", "Cole o link da atualização (repositório do GitHub, pasta de um servidor\n"
                                      "ou link do Google Drive do pacote). Vazio = link padrão:", initialvalue=atual, parent=win)
        if novo is None:
            return
        novo = novo.strip()
        if novo and not (base_do_link(novo) or id_do_link(novo)):
            messagebox.showerror("Link da atualização", "Não reconheci esse link.", parent=win)
            return
        caminhos.set("link_atualizacao", novo, so_se_existir=False)
        status.set("Link salvo. Clique em “Buscar atualização”.")

    # linha 1: atualização · linha 2: ferramentas e Fechar
    ttk.Button(linha1, text="🔎 Buscar atualização", command=_procurar).pack(side="left")
    btn_atualizar.pack(side="left", padx=6)
    ttk.Button(linha1, text="🔗 Link da atualização…", command=_mudar_link).pack(side="left")
    ttk.Button(linha2, text="⚙ Caminhos…", command=lambda: caminhos.dialogo(win)).pack(side="left")
    ttk.Button(linha2, text="📜 Logs", command=lambda: cpdf_logs.abrir_visor(win)).pack(side="left", padx=6)
    if base_do_link(link_atualizacao(programa)):                        # fonte com várias aplicações (GitHub): oferece instalar as outras
        ttk.Button(linha2, text="📦 Outros programas…", command=lambda: dialogo_programas(win, programa, pasta_programa)
                   ).pack(side="left")
    ttk.Button(linha2, text="Fechar", command=win.destroy).pack(side="right")

    # tamanho = o que o conteúdo precisa (muda com o zoom, a fonte e o tema), limitado à tela
    win.update_idletasks()
    larg = min(max(esc(760), win.winfo_reqwidth()), win.winfo_screenwidth() - 16)
    alt = min(max(esc(420), win.winfo_reqheight()), win.winfo_screenheight() - 72)
    win.geometry(f"{larg}x{alt}")
    win.minsize(larg, alt)
    return win


# ── Instalar OUTROS programas da mesma fonte (o versoes.json lista todos) ─────────────────────────────────────────────
def catalogo(programa: str) -> list:
    """Programas disponíveis na fonte de atualização deste programa (versoes.json). Cada item:
    {nome, versao, descricao, pasta, abrir, url}. Itens com "ocultar": true (programas aposentados) ficam de fora."""
    base = base_do_link(link_atualizacao(programa))
    if not base:
        return []
    dados = json.loads(_baixar(base + ARQ_VERSOES).decode("utf-8-sig"))
    lista = []
    for nome, info in (dados.get("programas") or {}).items():
        if info.get("ocultar") or not info.get("zip"):
            continue
        lista.append({"nome": nome, "versao": info.get("versao", ""), "descricao": info.get("descricao", ""),
                      "pasta": info.get("pasta") or nome, "abrir": info.get("abrir", ""), "url": base + info["zip"]})
    return lista


def pasta_instalada(item: dict, pasta_pai: str) -> str:
    """Onde o programa está instalado ao lado dos outros (pasta_pai/<pasta>), ou ''."""
    cand = os.path.join(pasta_pai, item["pasta"])
    if os.path.isdir(cand) and (not item.get("abrir") or os.path.isfile(os.path.join(cand, item["abrir"]))):
        return cand
    return ""


def _baixar_para_arquivo(url: str, destino: str, progresso=None):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=60) as resp, open(destino, "wb") as f:
        total = int(resp.headers.get("Content-Length") or 0)
        lido = 0
        while True:
            bloco = resp.read(1 << 20)
            if not bloco:
                break
            f.write(bloco)
            lido += len(bloco)
            if progresso and total:
                progresso(min(99, lido * 100 // total))


def instalar_programa(item: dict, pasta_pai: str, progresso=None) -> str:
    """Baixa o pacote do programa e o extrai em pasta_pai/<pasta>. Não mexe em nada se a pasta já existir. → caminho instalado."""
    destino = os.path.join(pasta_pai, item["pasta"])
    if os.path.exists(destino):
        raise FileExistsError(f"A pasta já existe: {destino}")
    fd, tmp = tempfile.mkstemp(suffix=".zip")
    os.close(fd)
    try:
        _baixar_para_arquivo(item["url"], tmp, progresso)
        raiz = os.path.abspath(destino)
        os.makedirs(raiz)
        try:
            with zipfile.ZipFile(tmp) as z:
                for info in z.infolist():
                    if info.is_dir():
                        continue
                    partes = info.filename.replace("\\", "/").split("/", 1)
                    rel = partes[1] if len(partes) == 2 else partes[0]
                    alvo = os.path.abspath(os.path.join(raiz, rel))
                    if not alvo.startswith(raiz + os.sep):
                        raise ValueError("o pacote tem um caminho suspeito: " + info.filename)
                    os.makedirs(os.path.dirname(alvo), exist_ok=True)
                    with open(alvo, "wb") as f:
                        f.write(z.read(info))
        except Exception:
            shutil.rmtree(raiz, ignore_errors=True)               # não deixa instalação pela metade
            raise
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass
    return destino


def dialogo_programas(master, programa: str, pasta_programa: str = None):
    """Janela 'Outros programas': lista o que a fonte de atualização oferece e instala ao lado deste programa."""
    import tkinter as tk
    from tkinter import ttk, messagebox, filedialog
    pasta_programa = os.path.abspath(pasta_programa or os.getcwd())
    pai = {"v": os.path.dirname(pasta_programa)}
    win = tk.Toplevel(master)
    win.title("Outros programas")
    win.transient(master)
    win.geometry(f"{esc(760)}x{esc(480)}")
    f = ttk.Frame(win, padding=14)
    f.pack(fill="both", expand=True)
    ttk.Label(f, text="Outros programas", font=("Segoe UI", 15, "bold")).pack(anchor="w")
    ttk.Label(f, text="Programas da mesma família, disponíveis na fonte de atualização. Cada um é instalado em uma pasta própria, "
                      "ao lado deste programa, e depois se atualiza sozinho pelo botão “Buscar atualização”.",
              wraplength=esc(700), justify="left", foreground="#4b5563").pack(anchor="w", pady=(2, 8))
    rod = ttk.Frame(f)
    rod.pack(side="bottom", fill="x", pady=(8, 0))
    lbl_pasta = tk.StringVar()
    ttk.Label(rod, textvariable=lbl_pasta, wraplength=esc(520), justify="left").pack(side="left")
    ttk.Button(rod, text="Fechar", command=win.destroy).pack(side="right")
    status = tk.StringVar(value="Consultando a lista de programas…")
    ttk.Label(f, textvariable=status, wraplength=esc(700), justify="left").pack(anchor="w", pady=(0, 6))
    lista_f = ttk.Frame(f)
    lista_f.pack(fill="both", expand=True)
    estado = {"itens": []}

    def _rotulo_pasta():
        lbl_pasta.set(f"Instalar em: {pai['v']}")

    def _trocar_pasta():
        novo = filedialog.askdirectory(parent=win, title="Pasta onde instalar (uma subpasta será criada)", initialdir=pai["v"])
        if novo:
            pai["v"] = novo
            _rotulo_pasta()
            _desenhar()
    ttk.Button(rod, text="Trocar pasta…", command=_trocar_pasta).pack(side="left", padx=8)
    _rotulo_pasta()

    def _instalar(item, botao):
        if not messagebox.askyesno("Instalar", f"Instalar {item['nome']}?\n\nSerá criada a pasta:\n{os.path.join(pai['v'], item['pasta'])}\n\n"
                                   "O download pode levar alguns minutos (precisa de internet).", parent=win):
            return
        botao.config(state="disabled")

        def _t():
            try:
                destino = instalar_programa(item, pai["v"], progresso=lambda p: win.after(0, lambda: status.set(f"Baixando {item['nome']}… {p}%")))
                erro = None
            except Exception as e:
                destino, erro = "", e

            def _fim():
                if erro:
                    status.set("")
                    botao.config(state="normal")
                    messagebox.showerror("Instalar", f"Não consegui instalar:\n{erro}", parent=win)
                    return
                status.set(f"✔ {item['nome']} instalado em {destino}")
                _desenhar()
                inst = os.path.join(destino, "Instalar_Dependencias.bat")
                if os.path.isfile(inst) and messagebox.askyesno(
                        "Instalar", f"{item['nome']} foi instalado.\n\nRodar agora o instalador das bibliotecas (Instalar_Dependencias.bat)? "
                        "Ele precisa de internet e abre uma janela preta.", parent=win):
                    try:
                        os.startfile(inst)
                    except Exception as e:
                        messagebox.showerror("Instalar", f"Não consegui abrir o instalador:\n{e}", parent=win)
            try:
                win.after(0, _fim)
            except Exception:
                pass
        threading.Thread(target=_t, daemon=True).start()

    def _abrir(item):
        arq = os.path.join(pasta_instalada(item, pai["v"]), item["abrir"]) if item.get("abrir") else ""
        try:
            os.startfile(arq)
        except Exception as e:
            messagebox.showerror("Abrir", f"Não consegui abrir:\n{e}", parent=win)

    def _desenhar():
        for w in lista_f.winfo_children():
            w.destroy()
        for item in estado["itens"]:
            linha = ttk.Frame(lista_f)
            linha.pack(fill="x", pady=5)
            texto = ttk.Frame(linha)
            texto.pack(side="left", fill="x", expand=True)
            ttk.Label(texto, text=f"{item['nome']}   ·   v{item['versao']}", font=("Segoe UI", 11, "bold")).pack(anchor="w")
            if item["descricao"]:
                ttk.Label(texto, text=item["descricao"], wraplength=esc(520), justify="left", foreground="#4b5563").pack(anchor="w")
            if item["nome"] == programa:
                ttk.Label(linha, text="este programa").pack(side="right")
            elif pasta_instalada(item, pai["v"]):
                ttk.Button(linha, text="▶ Abrir", command=lambda i=item: _abrir(i)).pack(side="right")
                ttk.Label(linha, text="✔ já instalado  ").pack(side="right")
            else:
                b = ttk.Button(linha, text="⬇ Instalar")
                b.config(command=lambda i=item, bb=b: _instalar(i, bb))
                b.pack(side="right")
            ttk.Separator(lista_f).pack(fill="x")

    def _carregar():
        try:
            itens, erro = catalogo(programa), None
        except Exception as e:
            itens, erro = [], e

        def _fim():
            if erro:
                status.set(f"Não consegui consultar a lista: {erro}")
            elif not itens:
                status.set("Nenhum outro programa disponível nesta fonte de atualização.")
            else:
                status.set("")
                estado["itens"] = itens
                _desenhar()
        try:
            win.after(0, _fim)
        except Exception:
            pass
    threading.Thread(target=_carregar, daemon=True).start()
    return win


def link_sugestao(programa: str, versao: str) -> str:
    """Endereço da página 'nova sugestão' (GitHub Issues) já com título e versão preenchidos.
    Não leva e-mail, nome nem arquivos: só o nome do programa, a versão e o Windows."""
    import platform
    import urllib.parse
    repo = (LINKS_PADRAO.get(programa) or LINKS_PADRAO.get("Central PDF") or "").rstrip("/")
    corpo = (f"**Programa:** {programa} {versao}\n**Sistema:** {platform.system()} {platform.release()}\n\n"
             "### O que você sugere ou o que deu errado?\n\n\n\n"
             "> Não cole dados de clientes nem de processos: esta página é pública.\n")
    return f"{repo}/issues/new?" + urllib.parse.urlencode({"title": f"[{programa}] ", "body": corpo}, quote_via=urllib.parse.quote)


def abrir_sugestao(programa: str, versao: str) -> bool:
    """Abre no navegador a página para escrever uma sugestão (precisa de conta no GitHub). Nada é enviado pelo programa."""
    import webbrowser
    try:
        return bool(webbrowser.open(link_sugestao(programa, versao)))
    except Exception:
        return False
