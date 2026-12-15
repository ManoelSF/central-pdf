# -*- coding: utf-8 -*-
"""
cpdf_app.py — o mínimo em comum para os programas menores (versão, atualização, logs, caminhos).

    import cpdf_app
    cpdf_app.instalar_menu(root, "Mudar de Pasta", VERSAO, pasta_do_programa)   # menu "Ajuda" na janela
    @cpdf_app.registrar("Mudar de Pasta", VERSAO, "executar")                   # grava em arquivo o que a função fez
    def _executar(self): ...
    sessao = cpdf_app.Sessao("Renomear Docs", VERSAO)                       # um log para a sessão inteira
    sessao.escrever("renomeou ...")
Tudo é opcional: se algum módulo cpdf_* faltar, o programa continua funcionando como antes.
"""
import atexit
import functools
import os
import sys
import traceback

try:
    import cpdf_caminhos
    import cpdf_logs
    import cpdf_versao
except Exception:                                # pacote sem os módulos: nada acontece
    cpdf_caminhos = cpdf_logs = cpdf_versao = None


def instalar_menu(root, programa, versao, pasta_programa=None, com_caminhos=True):
    """Acrescenta o menu “Ajuda” (versão/atualização, logs, caminhos) à janela e avisa se houver versão nova."""
    if not cpdf_versao:
        return None
    import tkinter as tk
    pasta_programa = pasta_programa or os.getcwd()
    try:
        atual = root.cget("menu")
        barra = root.nametowidget(atual) if atual else tk.Menu(root)
    except Exception:
        barra = tk.Menu(root)
    ajuda = tk.Menu(barra, tearoff=0)
    ajuda.add_command(label=f"ℹ Sobre / versão {versao} / atualizar…",
                      command=lambda: cpdf_versao.dialogo_sobre(root, programa, versao, pasta_programa))
    ajuda.add_command(label="📜 Logs das últimas 3 operações…", command=lambda: cpdf_logs.abrir_visor(root))
    if com_caminhos and cpdf_caminhos:
        ajuda.add_command(label="⚙ Caminhos dos programas…", command=lambda: cpdf_caminhos.dialogo(root))
    barra.add_cascade(label="Ajuda", menu=ajuda)
    root.config(menu=barra)

    def _nova(r):
        try:
            ajuda.entryconfig(0, label=f"⬆ NOVA VERSÃO {r['nova']} disponível — clique aqui")
            barra.entryconfig("Ajuda", label="Ajuda ⬆")
        except Exception:
            pass
    cpdf_versao.verificar_em_segundo_plano(root, programa, versao, _nova)
    return ajuda


class _Tee:
    """Copia o que o programa imprime (print) para o arquivo de log, sem atrapalhar a saída normal."""

    def __init__(self, destino, registro):
        self._d, self._r, self._buf = destino, registro, ""

    def write(self, texto):
        try:
            if self._d:
                self._d.write(texto)
        except Exception:
            pass
        self._buf += texto
        while "\n" in self._buf:
            linha, self._buf = self._buf.split("\n", 1)
            self._r.escrever(linha)
        return len(texto)

    def flush(self):
        try:
            if self._d:
                self._d.flush()
        except Exception:
            pass


def registrar(programa, versao, ferramenta=None):
    """Decorador: tudo o que a função (ou método) fizer — print, self._log(...), erro — vai para o log em arquivo
    (ficam as 3 últimas operações). A função precisa fazer TODO o trabalho (não pode só disparar uma thread)."""
    def deco(fn):
        @functools.wraps(fn)
        def wrapper(*args, **kwargs):
            if not cpdf_logs:
                return fn(*args, **kwargs)
            reg = cpdf_logs.Registro(programa, ferramenta or fn.__name__, versao)
            antigos = (sys.stdout, sys.stderr)
            sys.stdout, sys.stderr = _Tee(antigos[0], reg), _Tee(antigos[1], reg)
            self_ = args[0] if args else None
            log_original = None
            if self_ is not None and callable(getattr(self_, "_log", None)):      # métodos de telas com self._log(msg)
                log_original = self_._log

                def _log_com_arquivo(msg, *a, **k):
                    reg.escrever(msg)
                    return log_original(msg, *a, **k)
                try:
                    self_._log = _log_com_arquivo
                except Exception:
                    log_original = None
            status = "concluído"
            try:
                return fn(*args, **kwargs)
            except BaseException as e:
                status = "ERRO: " + str(e)
                reg.escrever("❌ ERRO NÃO TRATADO:\n" + traceback.format_exc())
                raise
            finally:
                sys.stdout, sys.stderr = antigos
                if log_original is not None:
                    try:
                        self_._log = log_original
                    except Exception:
                        pass
                    try:
                        del self_.__dict__["_log"]            # volta ao método da classe
                    except Exception:
                        self_._log = log_original
                reg.fechar(status)
        return wrapper
    return deco


class Sessao:
    """Um único arquivo de log para uma 'sessão' longa (ex.: um lote de arquivos renomeados um a um).
    O arquivo só é criado na primeira linha escrita e é fechado ao encerrar o programa."""

    def __init__(self, programa, versao, ferramenta="sessao"):
        self.programa, self.versao, self.ferramenta = programa, versao, ferramenta
        self._reg = None
        atexit.register(self.fechar)

    def escrever(self, texto):
        if not cpdf_logs:
            return
        try:
            if self._reg is None:
                self._reg = cpdf_logs.Registro(self.programa, self.ferramenta, self.versao)
            self._reg.escrever(texto)
        except Exception:
            pass

    def fechar(self, status="sessão encerrada"):
        if self._reg is not None:
            try:
                self._reg.fechar(status)
            except Exception:
                pass
            self._reg = None
