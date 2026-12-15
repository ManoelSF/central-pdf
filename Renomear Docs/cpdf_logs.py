# -*- coding: utf-8 -*-
"""
cpdf_logs.py — log em ARQUIVO das últimas operações de cada programa.

Cada vez que uma ferramenta roda ("operação"), tudo o que aparece na área de log da tela também vai para
um arquivo  <pasta do programa>\\logs\\AAAA-MM-DD_HHMMSS_<ferramenta>.log . Ficam só as 3 últimas
operações do programa (as mais antigas são apagadas).

    from cpdf_logs import RegistroMixin, abrir_visor
    class MinhaAba(RegistroMixin, ...):          # a aba ganha _reg_iniciar/_reg_escrever/_reg_fim
        ...
"""
import os
import sys
import time
import threading
import traceback

def esc(px):
    """Tamanho em pixels ajustado ao zoom do Windows (só os programas com tema_central tratam; nos outros fica como está).
    A importação é feita na hora do uso para não criar importação circular com o tema_central."""
    try:
        from tema_central import esc as _esc
        return _esc(px)
    except Exception:
        return int(px)

MANTER = 3
_LOCK = threading.Lock()


def pasta_logs() -> str:
    """<pasta do programa>\\logs  (a pasta do programa é a pasta de trabalho: os .bat e atalhos já entram nela)."""
    base = os.environ.get("CPDF_LOGS") or os.path.join(os.getcwd(), "logs")
    return base


def _nome_seguro(txt: str) -> str:
    ok = "".join(c if (c.isalnum() or c in "-_") else "_" for c in str(txt))
    return ok.strip("_")[:40] or "operacao"


def rotacionar(pasta: str = None, manter: int = MANTER):
    pasta = pasta or pasta_logs()
    try:
        arqs = sorted((f for f in os.listdir(pasta) if f.lower().endswith(".log")),
                      key=lambda f: os.path.getmtime(os.path.join(pasta, f)), reverse=True)
        for velho in arqs[manter:]:
            try:
                os.remove(os.path.join(pasta, velho))
            except OSError:
                pass
    except OSError:
        pass


def listar(pasta: str = None):
    """Logs existentes, do mais novo para o mais antigo."""
    pasta = pasta or pasta_logs()
    try:
        arqs = [os.path.join(pasta, f) for f in os.listdir(pasta) if f.lower().endswith(".log")]
    except OSError:
        return []
    return sorted(arqs, key=os.path.getmtime, reverse=True)


class Registro:
    """Um arquivo de log de UMA operação."""

    def __init__(self, programa: str, ferramenta: str, versao: str = ""):
        self.caminho = None
        self.inicio = time.time()
        try:
            pasta = pasta_logs()
            os.makedirs(pasta, exist_ok=True)
            self.caminho = os.path.join(pasta, time.strftime("%Y-%m-%d_%H%M%S_") + _nome_seguro(ferramenta) + ".log")
            self._f = open(self.caminho, "w", encoding="utf-8-sig", buffering=1)   # BOM: o Bloco de Notas/PowerShell mostram os acentos certos
            self._f.write(f"Programa : {programa} {('v' + versao) if versao else ''}\n"
                          f"Ferramenta: {ferramenta}\n"
                          f"Início    : {time.strftime('%d/%m/%Y %H:%M:%S')}\n"
                          f"Pasta     : {os.getcwd()}\n" + "-" * 60 + "\n")
        except Exception:
            self._f = None

    def escrever(self, texto):
        if not self._f:
            return
        with _LOCK:
            try:
                self._f.write(str(texto).rstrip("\n") + "\n")
            except Exception:
                pass

    def fechar(self, status="concluído"):
        if not self._f:
            return
        with _LOCK:
            try:
                self._f.write("-" * 60 + f"\nFim       : {time.strftime('%d/%m/%Y %H:%M:%S')}  "
                              f"({time.time() - self.inicio:.0f}s)  — {status}\n")
                self._f.close()
            except Exception:
                pass
            self._f = None
        rotacionar()


class RegistroMixin:
    """Acrescente à classe da aba (antes da base). Usa self.NOME_PROGRAMA / VERSAO_PROGRAMA se existirem."""
    NOME_PROGRAMA = ""
    VERSAO_PROGRAMA = ""
    _registro = None

    def _reg_iniciar(self, ferramenta=None):
        self._reg_fim("interrompido por nova operação") if self._registro else None
        self._registro = Registro(self.NOME_PROGRAMA or os.path.basename(os.getcwd()),
                                  ferramenta or type(self).__name__, self.VERSAO_PROGRAMA)
        return self._registro

    def _reg_escrever(self, texto):
        r = self._registro
        if r:
            r.escrever(texto)

    def _reg_erro(self):
        self._reg_escrever("❌ ERRO NÃO TRATADO:\n" + traceback.format_exc())

    def _reg_fim(self, status="concluído"):
        r, self._registro = self._registro, None
        if r:
            r.fechar(status)


def abrir_visor(master, pasta: str = None):
    """Janela com as últimas operações: escolher uma, ler o conteúdo, abrir o arquivo/pasta."""
    import tkinter as tk
    from tkinter import ttk, scrolledtext

    pasta = pasta or pasta_logs()
    win = tk.Toplevel(master)
    win.title("Logs das últimas operações")
    win.geometry(f"{esc(900)}x{esc(560)}")
    win.transient(master)
    topo = ttk.Frame(win)
    topo.pack(fill="x", padx=10, pady=8)
    ttk.Label(topo, text=f"Pasta: {pasta}   (ficam só as {MANTER} últimas operações)", foreground="#6b7280").pack(side="left")
    corpo = ttk.Frame(win)
    corpo.pack(fill="both", expand=True, padx=10)
    lista = tk.Listbox(corpo, width=36, exportselection=False)
    lista.pack(side="left", fill="y")
    txt = scrolledtext.ScrolledText(corpo, font=("Consolas", 9), state="disabled", wrap="word")
    txt.pack(side="left", fill="both", expand=True, padx=(8, 0))
    arqs = listar(pasta)
    for a in arqs:
        lista.insert("end", os.path.basename(a)[:-4])
    if not arqs:
        lista.insert("end", "(nenhuma operação registrada ainda)")

    def _mostrar(_e=None):
        sel = lista.curselection()
        if not sel or not arqs:
            return
        try:
            conteudo = open(arqs[sel[0]], "r", encoding="utf-8-sig", errors="replace").read()
        except OSError as e:
            conteudo = str(e)
        txt.config(state="normal")
        txt.delete("1.0", "end")
        txt.insert("1.0", conteudo)
        txt.config(state="disabled")
    lista.bind("<<ListboxSelect>>", _mostrar)
    if arqs:
        lista.selection_set(0)
        _mostrar()
    barra = ttk.Frame(win)
    barra.pack(fill="x", padx=10, pady=8)
    ttk.Button(barra, text="📂 Abrir pasta", command=lambda: os.path.isdir(pasta) and os.startfile(pasta)).pack(side="left")
    ttk.Button(barra, text="Fechar", command=win.destroy).pack(side="right")
    return win
