# -*- coding: utf-8 -*-
"""Núcleo: importações comuns, localização do Tesseract, funções de apoio, Tooltip, AbaBase e AbaGrupo."""
import os
import re
import io
import json
import shutil
import unicodedata
import threading
import concurrent.futures
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext, simpledialog
from pathlib import Path
from PIL import Image, ImageTk
import difflib
import bisect
import fitz
import pytesseract
import pandas as pd
from pytesseract import Output as _TessOutput
import pymupdf
try:
    from desfazer import Diario
except ImportError:    # módulo ausente: o programa funciona, só sem o botão Desfazer
    Diario = None
from mesa_visual import MesaVisual, aplicar_compressao      # mesa visual de PDF (miniaturas, cortes, limite de MB…)
try:                   # arrastar e soltar arquivos na janela (pip install tkinterdnd2)
    from tkinterdnd2 import TkinterDnD, DND_FILES
    _TkBase, TEM_DND = TkinterDnD.Tk, True
except Exception:
    _TkBase, TEM_DND, DND_FILES = tk.Tk, False, None
try:                   # plano B: arrastar e soltar pelo próprio Windows (não precisa instalar nada)
    import drop_nativo
    TEM_DROP_NATIVO = drop_nativo.disponivel()
except Exception:
    drop_nativo, TEM_DROP_NATIVO = None, False
from tema_central import (PALETA, esc, passos_roda, rolagem_da_roda, COR_FUNDO, COR_CARTAO, COR_BORDA, COR_TEXTO, COR_TEXTO_SUAVE, COR_ACENTO,
                          COR_ACENTO_ESC, COR_NAV, COR_NAV_HOVER, COR_NAV_ATIVO, COR_NAV_TEXTO,
                          COR_NAV_TITULO, FONTE, aplicar_tema, AjudaRecolhivel,
                          definir_app_id, aplicar_icone, poppler_embutido, semear_config,
                          criar_planilha_vazia)

import cpdf_caminhos as caminhos           # arquivo único de caminhos (planilha, Tesseract, pastas de rede...)
import cpdf_logs                            # log em arquivo das últimas 3 operações
import cpdf_versao                          # versão e atualização
from cpdf_logs import RegistroMixin

# Pasta do programa (onde estão CONFIGURACAO.json, sufixos.txt...): a pasta acima de "modulos_central".
PASTA_PROGRAMA = Path(__file__).resolve().parent.parent

NOME_PROGRAMA = "Central PDF"
VERSAO = "2026.12.4"         # AAAA.MM.DD (acrescente .2, .3... se houver mais de uma no dia)


def _achar_tesseract():
    """Acha o tesseract.exe nos lugares comuns (cada PC instala num lugar)."""
    import shutil as _sh
    g = caminhos.get("tesseract")
    if g and os.path.exists(g):          # caminho único (⚙ Caminhos)
        return caminhos.caminho_seguro(g)
    candidatos = [
        os.path.join(str(PASTA_PROGRAMA), "tesseract", "tesseract.exe"),          # o que acompanha o instalador (não precisa de administrador)
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Tesseract-OCR", "tesseract.exe"),
        os.path.join(os.path.expanduser("~"), "Tesseract-OCR", "tesseract.exe"),
        _sh.which("tesseract") or "",
    ]
    for c in candidatos:
        if c and os.path.exists(c):
            return caminhos.caminho_seguro(c)      # acento no nome do usuário quebra o Tesseract: usa a forma curta do caminho
    return "tesseract"

TESSERACT_DEFAULT = _achar_tesseract()

CONFIG_FILE = "CONFIGURACAO.json"


def normalizar_texto(texto: str) -> str:
    texto = unicodedata.normalize("NFD", str(texto))
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", texto).strip().upper()


def nome_arquivo_seguro(nome: str) -> str:
    nome = unicodedata.normalize("NFKD", nome)
    nome = "".join(c for c in nome if not unicodedata.combining(c))
    name_clean = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", nome)
    return re.sub(r"\s+", " ", name_clean).strip()


def resolver_origem(valor):
    """Origem pode ser uma pasta OU um arquivo único.
    Devolve (pasta, nome_do_arquivo_ou_None)."""
    v = (valor or "").strip()
    if v and os.path.isfile(v):
        return os.path.dirname(v), os.path.basename(v)
    return v, None



def resolver_lista(valor):
    """Origem pode ser uma pasta OU vários arquivos escolhidos (separados por '|').
    Devolve (pasta, [caminhos] ou None)."""
    v = (valor or "").strip()
    if "|" in v:
        caminhos = [p for p in v.split("|") if p.strip() and os.path.isfile(p.strip())]
        pasta = os.path.dirname(caminhos[0]) if caminhos else ""
        return pasta, [p.strip() for p in caminhos]
    return v, None



def carregar_planilha_funcionarios(caminho_xlsx: str) -> dict:
    """{RE: NOME} da base de funcionários — aceita .xlsx e .csv (ex.: clientes.csv)."""
    return caminhos.carregar_re_nome(caminho_xlsx)


# ──────────────────────────────────────────────────────────────────────────────
#  INFRAESTRUTURA COMPARTILHADA DAS ABAS (Tooltip / AbaBase)
# ──────────────────────────────────────────────────────────────────────────────

class Tooltip:
    def __init__(self, widget, texto):
        self.widget = widget
        self.texto = texto
        self.janela = None
        widget.bind("<Enter>", self._mostrar)
        widget.bind("<Leave>", self._esconder)

    def _mostrar(self, _e=None):
        if self.janela or not self.texto:
            return
        x = self.widget.winfo_rootx() + 16
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        self.janela = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        tk.Label(tw, text=self.texto, justify="left", background=PALETA["tip_bg"], foreground=PALETA["tip_fg"],
                 relief="solid", borderwidth=1, font=(FONTE, 9),
                 wraplength=esc(420), padx=8, pady=5).pack()

    def _esconder(self, _e=None):
        if self.janela:
            self.janela.destroy()
            self.janela = None


class AbaBase(RegistroMixin, ttk.Frame):
    NOME_PROGRAMA = NOME_PROGRAMA
    VERSAO_PROGRAMA = VERSAO

    def __init__(self, parent):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        self._cancelar = threading.Event()
        self._executando = False
        self._diario = Diario(type(self).__name__, ignorar=(CONFIG_FILE,)) if Diario else None

        # ── Contêiner com rolagem vertical para a aba inteira ────────────────
        # Garante que, mesmo com a janela pequena ou muito conteúdo, dê para
        # rolar até o final (botão de executar, área de log, etc.). Todo
        # widget de cada aba deve ser filho de self._conteudo, não de self.
        canvas = tk.Canvas(self, highlightthickness=0, bg=COR_FUNDO)
        scrollbar = ttk.Scrollbar(self, orient="vertical", command=canvas.yview)
        self._conteudo = ttk.Frame(canvas)

        self._conteudo.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        janela_canvas = canvas.create_window((0, 0), window=self._conteudo, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        def _ajustar_largura(event):
            canvas.itemconfig(janela_canvas, width=event.width)
        canvas.bind("<Configure>", _ajustar_largura)

        rolagem_da_roda(canvas)

    def _tooltip(self, widget, texto):
        Tooltip(widget, texto)
        return widget

    def _criar_area_log(self, height=10, expand=False):
        parent = self._conteudo
        barra = ttk.Frame(parent)
        barra.pack(fill="x", padx=10)
        self.lbl_status = ttk.Label(barra, text="", style="Suave.TLabel")
        self.lbl_status.pack(side="left")
        self.btn_cancelar = ttk.Button(barra, text="⏹ Cancelar",
                                       command=self._pedir_cancelamento, state="disabled")
        self.btn_cancelar.pack(side="right", padx=2)
        self.btn_abrir_destino = ttk.Button(barra, text="📂 Abrir Pasta de Destino",
                                            command=self._abrir_pasta_destino)
        self.btn_abrir_destino.pack(side="right", padx=2)
        self.btn_desfazer = ttk.Button(barra, text="↩ Desfazer", command=self._desfazer,
                                       state="disabled", style="Perigo.TButton")
        self.btn_desfazer.pack(side="right", padx=2)
        self._tooltip(self.btn_desfazer,
                      "Desfaz a última execução desta ferramenta: apaga os arquivos criados, "
                      "devolve os renomeados/movidos e restaura os sobrescritos ou apagados.")
        self.btn_limpar_log = ttk.Button(barra, text="🧹 Limpar", command=self._limpar_log)
        self.btn_limpar_log.pack(side="right", padx=2)
        btn_logs = ttk.Button(barra, text="📜 Logs", command=lambda: cpdf_logs.abrir_visor(self.winfo_toplevel()))
        btn_logs.pack(side="right", padx=2)
        self._tooltip(btn_logs, "Mostra o log das últimas 3 operações deste programa (ficam gravados em arquivo na pasta 'logs').")
        self.progresso = ttk.Progressbar(parent, mode="indeterminate", length=200)
        self.log_box = scrolledtext.ScrolledText(
            parent, height=height, state="disabled", bg=PALETA["log_bg"], fg=PALETA["log_fg"],
            font=("Consolas", 9), relief="flat", padx=8, pady=6, insertbackground=PALETA["log_fg"],
            highlightthickness=1, highlightbackground=PALETA["borda"], highlightcolor=PALETA["borda"])
        for tag, cor in (("ok", PALETA["log_ok"]), ("erro", PALETA["log_erro"]), ("aviso", PALETA["log_aviso"]),
                         ("info", PALETA["log_info"]), ("fim", PALETA["log_ok"])):
            self.log_box.tag_configure(tag, foreground=cor)
        self.log_box.tag_configure("fim", foreground=PALETA["log_ok"], font=("Consolas", 9, "bold"))
        self.log_box.tag_configure("dica", foreground=PALETA["log_dim"], font=("Segoe UI", 9, "italic"))
        try:                                    # a barra antiga do ScrolledText não segue o visual: troca pela do tema
            self.log_box.vbar.pack_forget()
            _barra_log = ttk.Scrollbar(self.log_box.frame, orient="vertical", command=self.log_box.yview)
            _barra_log.pack(side="right", fill="y", before=self.log_box)
            self.log_box.configure(yscrollcommand=_barra_log.set)
        except (tk.TclError, AttributeError):
            pass
        self._log_dica = True
        self.log_box.config(state="normal")
        self.log_box.insert("end", "O andamento do que você pedir aparece aqui.", "dica")
        self.log_box.config(state="disabled")
        self.log_box.pack(fill="x", padx=10, pady=(5, 15))

    _TAGS_LOG = (("✓", "ok"), ("✔", "ok"), ("✅", "ok"), ("✨", "fim"), ("❌", "erro"), ("⛔", "erro"),
                 ("⚠", "aviso"), ("📊", "info"), ("📄", "info"), ("📂", "info"), ("🔎", "info"),
                 ("🔍", "info"), ("⏳", "info"), ("ℹ", "info"), ("📋", "info"), ("📝", "info"))

    # ── Desfazer ─────────────────────────────────────────────────────────────
    def _atualizar_desfazer(self):
        """Habilita o botão Desfazer se a última execução mexeu em arquivos."""
        try:
            tem = bool(self._diario and self._diario.tem_o_que_desfazer())
            self.btn_desfazer.config(state="normal" if tem else "disabled")
            if tem:
                self._log(f"↩ Pode ser desfeito: {self._diario.resumo()}")
        except Exception:
            pass

    def _apos_desfazer(self):
        """Gancho: abas com prévia/lista podem sobrescrever para atualizar a tela."""
        reanalisar = getattr(self, "_analisar", None)
        if callable(reanalisar):
            self.after(200, reanalisar)

    def _desfazer(self):
        if not self._diario or not self._diario.tem_o_que_desfazer():
            messagebox.showinfo("Desfazer", "Não há nada para desfazer nesta ferramenta.")
            return
        if self._executando:
            messagebox.showinfo("Desfazer", "Aguarde o término do processamento.")
            return
        if not messagebox.askyesno(
                "Desfazer última execução",
                f"Desfazer a última execução?\n\n{self._diario.resumo()}\n\n"
                "Arquivos criados serão apagados e os demais voltarão ao estado anterior."):
            return
        self._log("\n↩ Desfazendo…")
        resultado = self._diario.desfazer()
        for linha in resultado.splitlines():
            self._log(("✔ " if linha[:1].isdigit() and "desfeita" in linha else "") + linha)
        self.btn_desfazer.config(state="disabled")
        self._set_status("↩ Execução desfeita")
        self._apos_desfazer()

    def _limpar_log(self):
        self._log_dica = False
        self.log_box.config(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.config(state="disabled")

    def _criar_linha_selecao(self, master, label, var, row, arquivo=False, unico=False):
        ttk.Label(master, text=label).grid(row=row, column=0, sticky="w", **self.pad)
        ttk.Entry(master, textvariable=var, width=60).grid(row=row, column=1, sticky="ew", **self.pad)

        def _escolher():
            ini = var.get().strip()
            ini = (os.path.dirname(ini) if arquivo else ini) if ini else ""
            ini = ini if os.path.isdir(ini) else None
            novo = (filedialog.askopenfilename(initialdir=ini, filetypes=[("PDF", "*.pdf"), ("Todos", "*.*")])
                    if arquivo else filedialog.askdirectory(initialdir=ini))
            if novo:
                var.set(novo)
        ttk.Button(master, text="…", width=3, command=_escolher).grid(row=row, column=2, **self.pad)
        if unico:
            self._botao_arquivo(master, var, row, 3)
        master.columnconfigure(1, weight=1)

    def _log(self, msg):
        self._reg_escrever(msg)                  # também vai para o arquivo de log da operação em andamento
        def _do():
            texto = str(msg)
            marca = texto.lstrip()[:1]
            tag = next((t for s, t in self._TAGS_LOG if marca == s[0]), None)
            self.log_box.config(state="normal")
            if getattr(self, "_log_dica", False):                  # tira a dica "O andamento aparece aqui" na 1ª mensagem
                self.log_box.delete("1.0", "end")
                self._log_dica = False
            if tag:
                self.log_box.insert("end", texto + "\n", tag)
            else:
                self.log_box.insert("end", texto + "\n")
            self.log_box.see("end")
            self.log_box.config(state="disabled")
        try:
            self.log_box.after(0, _do)
        except Exception:
            pass

    def _set_status(self, texto):
        try:
            self.lbl_status.after(0, lambda: self.lbl_status.config(text=texto))
        except Exception:
            pass

    def _pedir_cancelamento(self):
        self._cancelar.set()
        self._set_status("Cancelando…")

    def _cancelado(self):
        return self._cancelar.is_set()

    def _pasta_destino_atual(self):
        var = getattr(self, "var_pasta_abrir", None)
        if var is None:
            for attr in ("var_destino", "var_saida", "var_dest"):
                var = getattr(self, attr, None)
                if var is not None:
                    break
        if var is None:
            return ""
        try:
            return var.get().strip()
        except Exception:
            return ""

    def _abrir_pasta_destino(self):
        pasta = self._pasta_destino_atual()
        if not pasta or not os.path.isdir(pasta):
            messagebox.showinfo("Central PDF", "Pasta de destino não definida ou inexistente.")
            return
        try:
            os.startfile(pasta)
        except AttributeError:
            import subprocess
            subprocess.Popen(["xdg-open", pasta])
        except Exception as e:
            messagebox.showerror("Central PDF", f"Não foi possível abrir a pasta:\n{e}")

    def _iniciar_thread(self):
        if self._executando:
            return
        self._cancelar.clear()
        self._executando = True
        try:
            self.btn_cancelar.config(state="normal")
        except Exception:
            pass
        self._set_status("Processando…")
        try:
            self.progresso.pack(fill="x", padx=10, pady=(4, 0), before=self.log_box)
            self.progresso.start(12)
        except Exception:
            pass
        inicio = time.time()
        self._reg_iniciar(type(self).__name__)

        def _rodar():
            status = "concluído"
            try:
                if self._diario:
                    with self._diario.registrar():
                        self._processar()
                else:
                    self._processar()
                if self._cancelar.is_set():
                    status = "cancelado"
            except Exception as e:                     # antes o erro sumia (a thread morria em silêncio)
                status = "ERRO: " + str(e)
                self._reg_erro()
                self._log(f"❌ Erro inesperado: {e}  (detalhes em 📜 Logs)")
            finally:
                dur = time.time() - inicio
                self._executando = False
                self._reg_fim(status)
                def _fim():
                    self._atualizar_desfazer()
                    try:
                        self.btn_cancelar.config(state="disabled")
                        self.progresso.stop()
                        self.progresso.pack_forget()
                    except Exception:
                        pass
                    msg = "⏹ Cancelado" if self._cancelar.is_set() else "✅ Concluído"
                    try:
                        self.lbl_status.config(text=f"{msg} em {dur:.0f}s")
                    except Exception:
                        pass
                try:
                    self.after(0, _fim)
                except Exception:
                    pass

        threading.Thread(target=_rodar, daemon=True).start()

    def _escolher_arquivo_pdf(self, var):
        """Seleciona um PDF avulso como origem desta execução. A pasta que estava
        configurada é lembrada e volta ao fechar/salvar (ver _persistente)."""
        arq = filedialog.askopenfilename(filetypes=[("PDF e imagens", "*.pdf *.jpg *.jpeg *.png"), ("Todos", "*.*")])
        if not arq:
            return
        atual = var.get().strip()
        if not os.path.isfile(atual):
            if not hasattr(self, "_pasta_anterior"):
                self._pasta_anterior = {}
            self._pasta_anterior[str(var)] = atual
        var.set(arq)

    def _botao_arquivo(self, master, var, row, column):
        b = ttk.Button(master, text="📄", width=3, command=lambda: self._escolher_arquivo_pdf(var))
        b.grid(row=row, column=column, **self.pad)
        self._tooltip(b, "Usar UM arquivo PDF só nesta execução.\n"
                         "Ao fechar o programa, a pasta configurada anteriormente é restaurada.")
        return b

    def _botao_arquivos(self, master, var, row, column):
        """Escolhe VÁRIOS PDFs específicos (em vez da pasta toda) só nesta execução."""
        def _escolher():
            arqs = filedialog.askopenfilenames(filetypes=[("PDF", "*.pdf"), ("Todos", "*.*")])
            if not arqs:
                return
            atual = var.get().strip()
            if atual and os.path.isdir(atual):
                if not hasattr(self, "_pasta_anterior"):
                    self._pasta_anterior = {}
                self._pasta_anterior[str(var)] = atual
            var.set("|".join(arqs))
        b = ttk.Button(master, text="📄", width=3, command=_escolher)
        b.grid(row=row, column=column, **self.pad)
        self._tooltip(b, "Escolher arquivos PDF específicos (um ou vários) só nesta execução.\n"
                         "Ao fechar o programa, a pasta configurada anteriormente é restaurada.")
        return b

    # ── arrastar e soltar: o app entrega aqui os arquivos escolhidos ──
    EXTS_ACEITAS = (".pdf",)
    MULTI_ARQUIVOS = False
    _VARS_ENTRADA = ("var_entrada", "var_pdfs", "var_pasta", "var_pasta_origem", "var_origem", "var_base")

    def _var_para_arquivos(self):
        for nome in self._VARS_ENTRADA:
            v = getattr(self, nome, None)
            if isinstance(v, tk.StringVar):
                return v
        return None

    def aceita_arquivos(self):
        return self._var_para_arquivos() is not None

    def receber_arquivos(self, caminhos):
        """Preenche a entrada com o que foi arrastado. Devolve um texto curto dizendo o que foi feito."""
        var = self._var_para_arquivos()
        arquivos = [p for p in caminhos if os.path.isfile(p)]
        pastas = [p for p in caminhos if os.path.isdir(p)]
        extra = ""
        if arquivos and (self.MULTI_ARQUIVOS and len(arquivos) > 1):
            novo = "|".join(arquivos)
            msg = f"{len(arquivos)} arquivos prontos nesta ferramenta."
        elif arquivos:
            novo = arquivos[0]
            msg = f"“{os.path.basename(novo)}” pronto nesta ferramenta."
            if len(arquivos) > 1:
                extra = f" (esta ferramenta processa um arquivo por vez: usei só o primeiro dos {len(arquivos)})"
        else:
            novo = pastas[0]
            nome_pasta = os.path.basename(novo.rstrip("/\\")) or novo
            msg = f"Pasta “{nome_pasta}” pronta nesta ferramenta."
        atual = var.get().strip()
        if (os.path.isfile(novo) or "|" in novo) and atual and os.path.isdir(atual):
            if not hasattr(self, "_pasta_anterior"):
                self._pasta_anterior = {}
            self._pasta_anterior[str(var)] = atual          # a pasta configurada volta ao fechar
        var.set(novo)
        gancho = getattr(self, "_apos_receber", None)
        if callable(gancho):
            try:
                gancho()
            except Exception:
                pass
        return msg + extra

    def _persistente(self, var):
        """Valor da origem a gravar na configuração: se for um arquivo avulso,
        grava a pasta que estava antes."""
        v = var.get().strip()
        if v and (os.path.isfile(v) or "|" in v):
            return getattr(self, "_pasta_anterior", {}).get(str(var), "")
        return var.get()



class AbaGrupo(ttk.Frame):
    """Várias ferramentas parecidas numa só entrada do menu, como sub-abas.
    A 1ª sub-aba guarda a configuração "plana" (como sempre foi); as demais ficam em "_subabas"
    (e, se não houver, leem a configuração antiga que tinham no nível de cima)."""

    def __init__(self, parent, itens, config, legado=None):
        super().__init__(parent)
        legado = legado or {}
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True)
        self.partes = []                              # [(chave_antiga, instancia)]
        guardadas = (config or {}).get("_subabas", {})
        for n, (rotulo, chave, fabrica) in enumerate(itens):
            cfg = config if n == 0 else (guardadas.get(chave) or legado.get(chave) or {})
            inst = fabrica(self.nb, cfg or {})
            self.nb.add(inst, text="  " + rotulo + "  ")
            self.partes.append((chave, inst))
        self.btn_executar = None
        for _chave, inst in self.partes:              # destaque nos botões de executar
            btn = getattr(inst, "btn_executar", None)
            if btn is not None:
                try:
                    btn.configure(style="Accent.TButton")
                except Exception:
                    pass

    def obter_config(self) -> dict:
        cfg = dict(self.partes[0][1].obter_config())
        cfg["_subabas"] = {chave: inst.obter_config() for chave, inst in self.partes[1:]}
        return cfg


# ──────────────────────────────────────────────────────────────────────────────
#  ABA 3: RENOMEAR PDF POR RE (OCR + EXCEL BASE)
# ──────────────────────────────────────────────────────────────────────────────

def _sem_acento(texto: str) -> str:
    normalizado = unicodedata.normalize("NFD", str(texto))
    return "".join(c for c in normalizado if unicodedata.category(c) != "Mn")


def _normalizar_ocr(texto: str) -> str:
    texto = _sem_acento(texto).upper()
    texto = re.sub(r"[^A-Z0-9\s:]", " ", texto)
    return re.sub(r"\s+", " ", texto).strip()


def _normalizar_prefixo(prefixo: str) -> str:
    p = _sem_acento(prefixo).upper().strip()
    return p.rstrip(":- ")




# ──────────────────────────────────────────────────────────────────────────────
#  FERRAMENTAS INCORPORADAS DE SCRIPTS AVULSOS
#  (Duplicar PDF.py · add pag branca impares · troca nomes pj.py · listar_res.py)
# ──────────────────────────────────────────────────────────────────────────────

class _NadaContext:
    """Contexto vazio usado quando o módulo desfazer.py não está disponível."""
    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False



def _listar_pdfs(pasta: str):
    return sorted(f for f in os.listdir(pasta) if f.lower().endswith(".pdf"))



def _salvar_substituindo(doc, caminho: str):
    """Grava `doc` em `caminho` com segurança (arquivo temporário + replace)."""
    tmp = caminho + ".tmp_central"
    doc.save(tmp, garbage=4, deflate=True)
    doc.close()
    os.replace(tmp, caminho)

pytesseract.pytesseract.tesseract_cmd = TESSERACT_DEFAULT
