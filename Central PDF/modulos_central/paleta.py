# -*- coding: utf-8 -*-
"""Paleta de comandos (Ctrl+K): uma caixa de busca no meio da tela onde se digita o que quer fazer — "dividir", "girar",
"numerar folhas", "juntar pdfs" — e as ações/ferramentas que combinam aparecem; Enter executa. Como a "busca de ferramentas"
dos editores de PDF e dos programas modernos. A lógica de achar fica no programa (`itens(consulta)`); aqui é só a tela."""
import tkinter as tk
from tkinter import ttk

from tema_central import PALETA as P, FONTE, esc

MAX_LINHAS = 11


class Paleta(tk.Toplevel):
    """`itens(consulta)` devolve [dict(titulo, detalhe, atalho, secao, ativo, acao)] já em ordem. `acao()` é chamada ao confirmar."""

    def __init__(self, app, itens, texto_inicial=""):
        super().__init__(app)
        self.app, self._itens_fn = app, itens
        self._lista, self._sel = [], 0
        self._linhas = []
        self.withdraw()
        self.overrideredirect(True)
        self.configure(bg=P["borda"])
        larg = esc(640)
        corpo = tk.Frame(self, bg=P["fundo"])
        corpo.pack(fill="both", expand=True, padx=1, pady=1)

        topo = tk.Frame(corpo, bg=P["campo"])
        topo.pack(fill="x")
        tk.Label(topo, text="🔍", bg=P["campo"], fg=P["suave"], font=(FONTE, 13)).pack(side="left", padx=(14, 4), pady=10)
        self.var = tk.StringVar(value=texto_inicial)
        self.ent = tk.Entry(topo, textvariable=self.var, bg=P["campo"], fg=P["campo_txt"], insertbackground=P["campo_txt"],
                            relief="flat", font=(FONTE, 13), highlightthickness=0)
        self.ent.pack(side="left", fill="x", expand=True, padx=(0, 12), pady=10)
        tk.Frame(corpo, bg=P["borda"], height=1).pack(fill="x")
        self.area = tk.Frame(corpo, bg=P["fundo"])
        self.area.pack(fill="both", expand=True)
        self.rodape = tk.Label(corpo, bg=P["fundo"], fg=P["suave"], font=(FONTE, 8), anchor="w", padx=14, pady=5,
                               text="↑ ↓ escolhe   ·   Enter executa   ·   Esc fecha")
        self.rodape.pack(fill="x")

        self.var.trace_add("write", lambda *_: self._atualizar())
        self.ent.bind("<Down>", lambda e: self._mover(1))
        self.ent.bind("<Up>", lambda e: self._mover(-1))
        self.ent.bind("<Next>", lambda e: self._mover(5))
        self.ent.bind("<Prior>", lambda e: self._mover(-5))
        self.ent.bind("<Return>", lambda e: self._confirmar())
        self.bind("<Escape>", lambda e: self.destroy())
        self.ent.bind("<Escape>", lambda e: self.destroy())
        self._teve_foco = False
        self.ent.bind("<FocusIn>", lambda e: setattr(self, "_teve_foco", True))
        self.bind("<FocusOut>", self._perdeu_foco)

        self._larg = larg
        self._atualizar()
        self.update_idletasks()
        app.update_idletasks()
        x = app.winfo_rootx() + max(0, (app.winfo_width() - larg) // 2)
        y = app.winfo_rooty() + esc(90)
        self.geometry(f"{larg}x{self.winfo_reqheight()}+{x}+{y}")
        self.deiconify()
        self.lift()
        self.after(20, self._foco)

    def _foco(self):
        try:
            self.focus_force()
            self.ent.focus_force()
            self.ent.icursor("end")
        except tk.TclError:
            pass

    def _perdeu_foco(self, _e=None):
        if not self._teve_foco:                      # ainda nem ganhou o foco: não fecha sozinha
            return

        def _ver():
            try:
                f = self.focus_get()
            except (KeyError, tk.TclError):
                f = None
            if f is None or not str(f).startswith(str(self)):
                self.destroy()
        self.after(120, _ver)

    # ── lista ────────────────────────────────────────────────────────────────
    def _atualizar(self):
        try:
            self._lista = list(self._itens_fn(self.var.get()))[:MAX_LINHAS]
        except Exception as e:                       # a busca nunca pode derrubar a janela
            self._lista = [{"titulo": f"(erro na busca: {e})", "detalhe": "", "atalho": "", "secao": "", "ativo": False, "acao": None}]
        self._sel = 0
        try:
            self._desenhar()
        except tk.TclError:                           # janela fechada no meio
            pass

    def _desenhar(self):
        for w in self.area.winfo_children():
            w.destroy()
        self._linhas = []
        if not self._lista:
            tk.Label(self.area, text="Não achei nada para isso. Tente outras palavras (ex.: dividir, girar, juntar, numerar, comprimir).",
                     bg=P["fundo"], fg=P["suave"], font=(FONTE, 10), pady=18, padx=14, wraplength=self._larg - 40, justify="left").pack(anchor="w")
            self._ajustar()
            return
        secao_atual = None
        for i, it in enumerate(self._lista):
            if it.get("secao") and it["secao"] != secao_atual:
                secao_atual = it["secao"]
                tk.Label(self.area, text=secao_atual.upper(), bg=P["fundo"], fg=P["suave"], font=(FONTE, 8, "bold"), anchor="w",
                         padx=14).pack(fill="x", pady=(8, 2))
            lin = tk.Frame(self.area, bg=P["fundo"], cursor="hand2")
            lin.pack(fill="x", padx=6)
            cor = P["texto"] if it.get("ativo", True) else P["suave"]
            tit = tk.Label(lin, text=it["titulo"], bg=P["fundo"], fg=cor, font=(FONTE, 11), anchor="w", padx=8, pady=5)
            tit.pack(side="left")
            direita = tk.Label(lin, text=it.get("atalho") or "", bg=P["fundo"], fg=P["suave"], font=(FONTE, 9), padx=8)
            direita.pack(side="right")
            det = tk.Label(lin, text=it.get("detalhe") or "", bg=P["fundo"], fg=P["suave"], font=(FONTE, 9), anchor="w")
            det.pack(side="left", padx=(4, 0))
            widgets = (lin, tit, direita, det)
            for w in widgets:
                w.bind("<Button-1>", lambda e, k=i: self._clicou(k))
                w.bind("<Enter>", lambda e, k=i: self._marcar(k))
            self._linhas.append(widgets)
        self._marcar(0)
        self._ajustar()

    def _ajustar(self):
        self.update_idletasks()
        try:
            self.geometry(f"{self._larg}x{self.winfo_reqheight()}")
        except tk.TclError:
            pass

    def _marcar(self, k):
        if not self._linhas:
            return
        k = max(0, min(k, len(self._linhas) - 1))
        for j, ws in enumerate(self._linhas):
            ativo = j == k
            bg = P["sel_lista"] if ativo else P["fundo"]
            for w in ws:
                w.configure(bg=bg)
            ws[1].configure(fg=P["sel_lista_txt"] if ativo else (P["texto"] if self._lista[j].get("ativo", True) else P["suave"]))
            for w in (ws[2], ws[3]):
                w.configure(fg=P["sel_lista_txt"] if ativo else P["suave"])
        self._sel = k

    def _mover(self, d):
        self._marcar((self._sel + d) % len(self._linhas) if self._linhas else 0)
        return "break"

    def _clicou(self, k):
        self._marcar(k)
        self._confirmar()

    def _confirmar(self):
        if not self._lista:
            return "break"
        it = self._lista[self._sel]
        acao = it.get("acao")
        self.destroy()
        if acao:
            self.app.after(60, acao)
        return "break"
