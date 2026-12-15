# -*- coding: utf-8 -*-
"""Telas da Fase 3: ÍNDICE de pastas (pesquisa rápida), COMPARAR PDFs e FORMULÁRIOS (preencher / achatar)."""
import os
import subprocess
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import fitz

from modulos_central import analise_pdf as A
from modulos_central import busca_semantica as S
from modulos_central import comparar_arquivos as CMP
from modulos_central.nucleo import AbaBase, esc
from modulos_central.protocolo import AbaPDFLote


def _tabela(pai, colunas, larguras, altura=8):
    """Treeview com barra de rolagem. colunas = [(id, título)]. Devolve (frame, tree)."""
    fr = ttk.Frame(pai)
    tv = ttk.Treeview(fr, columns=[c for c, _t in colunas], show="headings", height=altura, selectmode="extended")
    for (c, t), w in zip(colunas, larguras):
        tv.heading(c, text=t)
        tv.column(c, width=esc(w), anchor="w", stretch=(c == colunas[-1][0]))
    sb = ttk.Scrollbar(fr, orient="vertical", command=tv.yview)
    tv.configure(yscrollcommand=sb.set)
    sb.pack(side="right", fill="y")
    tv.pack(side="left", fill="both", expand=True)
    return fr, tv


def _abrir_no_windows(caminho):
    try:
        os.startfile(caminho)
    except Exception as e:
        messagebox.showerror("Abrir", f"Não consegui abrir:\n{e}")


def _mostrar_na_pasta(caminho):
    try:
        subprocess.Popen(["explorer", "/select,", os.path.normpath(caminho)])
    except Exception:
        _abrir_no_windows(os.path.dirname(caminho))


# ══════════════════════════════════════════════════════════════════════════════
#  1) ÍNDICE DE PASTAS
# ══════════════════════════════════════════════════════════════════════════════
class AbaIndice(AbaBase):
    """Guarda o texto dos PDFs das pastas escolhidas num índice local e pesquisa em segundos (todas as pastas de uma vez)."""
    EXTS_ACEITAS = (".pdf",)
    MULTI_ARQUIVOS = True

    def __init__(self, parent, config):
        super().__init__(parent)
        self.pastas = [p for p in (config.get("pastas") or []) if p]
        self.var_recursivo = tk.BooleanVar(value=config.get("recursivo", True))
        self.var_ocr = tk.BooleanVar(value=config.get("ocr", False))
        self.var_termo = tk.StringVar(value=config.get("termo", ""))
        self.var_prefixo = tk.BooleanVar(value=config.get("prefixo", False))
        self.var_so_pastas = tk.BooleanVar(value=config.get("so_pastas", False))
        self.var_situacao = tk.StringVar(value="")
        # busca por significado (IA local, offline): preparo junto com o índice, modo de pesquisa e modelo escolhido
        self.var_semantica = tk.BooleanVar(value=config.get("semantica", False))
        self.var_modo = tk.StringVar(value=config.get("modo", "palavras") if config.get("modo") in ("palavras", "significado") else "palavras")
        self.var_misturar = tk.BooleanVar(value=config.get("misturar", True))
        self.var_modelo_sem = tk.StringVar(value=config.get("modelo_semantica") if config.get("modelo_semantica") in S.MODELOS else S.MODELO_PADRAO)
        self.var_sem_estado = tk.StringVar(value="")
        self._buscando = False
        self._achados = []
        self._criar_layout()
        self._atualizar_modo()
        self._atualizar_situacao()

    # ── tela ─────────────────────────────────────────────────────────────────
    def _criar_layout(self):
        frm = ttk.LabelFrame(self._conteudo, text=" 1) Pastas que entram no índice ")
        frm.pack(fill="x", **self.pad)
        frm.columnconfigure(0, weight=1)
        self.lista = tk.Listbox(frm, height=4, activestyle="dotbox", exportselection=False)
        self.lista.grid(row=0, column=0, rowspan=3, sticky="ew", padx=(10, 6), pady=6)
        for p in self.pastas:
            self.lista.insert("end", p)
        ttk.Button(frm, text="＋ Pasta…", command=self._add_pasta).grid(row=0, column=1, sticky="ew", padx=4, pady=(6, 2))
        ttk.Button(frm, text="＋ PDFs…", command=self._add_arquivos).grid(row=1, column=1, sticky="ew", padx=4, pady=2)
        ttk.Button(frm, text="Remover", command=self._remover).grid(row=2, column=1, sticky="ew", padx=4, pady=(2, 6))
        op = ttk.Frame(frm)
        op.grid(row=3, column=0, columnspan=2, sticky="w", padx=10)
        ttk.Checkbutton(op, text="Incluir subpastas", variable=self.var_recursivo).pack(side="left")
        c = ttk.Checkbutton(op, text="Ler também páginas escaneadas (OCR — demora, só na 1ª vez)", variable=self.var_ocr)
        c.pack(side="left", padx=(14, 0))
        self._tooltip(c, "Sem isto, só se acha texto de PDF digital. Com isto, cada página sem texto passa pelo OCR ao entrar no índice.")
        sem = ttk.Frame(frm)
        sem.grid(row=4, column=0, columnspan=2, sticky="ew", padx=10, pady=(4, 0))
        c2 = ttk.Checkbutton(sem, text="🧠 Preparar também a busca por significado (IA local, sem internet)", variable=self.var_semantica,
                             command=self._ao_marcar_semantica)
        c2.pack(side="left")
        self._tooltip(c2, "Ao atualizar o índice, cada página também ganha um “retrato do significado”, para você procurar descrevendo o assunto "
                          "em vez de adivinhar as palavras. Só a 1ª vez demora; depois só entra o que mudou.")
        ttk.Button(sem, text="⚙ Modelo…", command=self._escolher_modelo).pack(side="left", padx=8)
        ttk.Label(sem, textvariable=self.var_sem_estado, style="Suave.TLabel").pack(side="left", padx=4)
        lin = ttk.Frame(frm)
        lin.grid(row=5, column=0, columnspan=2, sticky="ew", padx=10, pady=(6, 8))
        self.btn_executar = ttk.Button(lin, text="🔄 Atualizar o índice", command=self._iniciar_thread)
        self.btn_executar.pack(side="left")
        ttk.Label(lin, textvariable=self.var_situacao, style="Suave.TLabel").pack(side="left", padx=12)
        ttk.Button(lin, text="Esvaziar índice", command=self._esvaziar).pack(side="right")

        pes = ttk.LabelFrame(self._conteudo, text=" 2) Pesquisar ")
        pes.pack(fill="both", expand=True, **self.pad)
        pes.columnconfigure(0, weight=1)
        modo = ttk.Frame(pes)
        modo.grid(row=0, column=0, columnspan=2, sticky="w", padx=10, pady=(8, 0))
        ttk.Label(modo, text="Pesquisar:").pack(side="left")
        ttk.Radiobutton(modo, text="por palavras (o texto escrito igual)", value="palavras", variable=self.var_modo,
                        command=self._atualizar_modo).pack(side="left", padx=(8, 12))
        ttk.Radiobutton(modo, text="🧠 por significado (descreva o assunto)", value="significado", variable=self.var_modo,
                        command=self._atualizar_modo).pack(side="left")
        e = ttk.Entry(pes, textvariable=self.var_termo)
        e.grid(row=1, column=0, sticky="ew", padx=(10, 6), pady=(6, 2))
        e.bind("<Return>", lambda _e: self._pesquisar())
        self.btn_pesquisar = ttk.Button(pes, text="🔎 Pesquisar", command=self._pesquisar)
        self.btn_pesquisar.grid(row=1, column=1, padx=(0, 10), pady=(6, 2))
        self.lbl_dica = ttk.Label(pes, style="Suave.TLabel", wraplength=esc(760), justify="left")
        self.lbl_dica.grid(row=2, column=0, columnspan=2, sticky="w", padx=10)
        opc = ttk.Frame(pes)
        opc.grid(row=3, column=0, columnspan=2, sticky="w", padx=10, pady=(2, 0))
        self.chk_prefixo = ttk.Checkbutton(opc, text="Começo da palavra (resc encontra rescisão)", variable=self.var_prefixo)
        self.chk_misturar = ttk.Checkbutton(opc, text="Dar destaque a nomes próprios, números e “frases entre aspas” — recomendado", variable=self.var_misturar)
        self.chk_pastas = ttk.Checkbutton(opc, text="Só nas pastas da lista acima", variable=self.var_so_pastas)
        self.chk_pastas.pack(side="right", padx=(14, 0))
        self.chk_prefixo.pack(side="left")
        fr, self.tv = _tabela(pes, [("arq", "Arquivo"), ("pag", "Pág."), ("sim", "Parecença"), ("trecho", "Trecho")], [250, 50, 80, 430], altura=9)
        fr.grid(row=4, column=0, columnspan=2, sticky="nsew", padx=10, pady=6)
        pes.rowconfigure(4, weight=1)
        self.tv.bind("<Double-Button-1>", lambda _e: self._ver())
        self.lbl_resultado = ttk.Label(pes, text="", style="Suave.TLabel")
        self.lbl_resultado.grid(row=5, column=0, columnspan=2, sticky="w", padx=10)
        bt = ttk.Frame(pes)
        bt.grid(row=6, column=0, columnspan=2, sticky="w", padx=10, pady=(2, 8))
        for rot, cmd in (("👁 Ver a página", self._ver), ("📄 Abrir o arquivo", self._abrir), ("📂 Mostrar na pasta", self._pasta),
                         ("✏ Abrir no Editar PDF", self._no_editor), ("📤 Extrair as páginas achadas…", self._extrair)):
            ttk.Button(bt, text=rot, command=cmd).pack(side="left", padx=(0, 6))
        self._criar_area_log(height=6)

    # ── lista de pastas ──────────────────────────────────────────────────────
    def _add(self, caminho):
        caminho = os.path.normpath(caminho)
        if caminho and caminho not in self.pastas:
            self.pastas.append(caminho)
            self.lista.insert("end", caminho)

    def _add_pasta(self):
        p = filedialog.askdirectory(parent=self.winfo_toplevel(), title="Pasta com PDFs")
        if p:
            self._add(p)

    def _add_arquivos(self):
        for p in filedialog.askopenfilenames(parent=self.winfo_toplevel(), filetypes=[("PDF", "*.pdf")]):
            self._add(p)

    def _remover(self):
        sel = self.lista.curselection()
        if not sel:
            return
        p = self.pastas[sel[0]]
        del self.pastas[sel[0]]
        self.lista.delete(sel[0])
        if messagebox.askyesno("Índice", f"Tirar também do índice o que veio de:\n{p}\n?", parent=self.winfo_toplevel()):
            con = A.abrir_indice()
            try:
                A.esquecer(con, p)
            finally:
                con.close()
            self._atualizar_situacao()

    def aceita_arquivos(self):
        return True

    def receber_arquivos(self, caminhos):
        n = 0
        for p in caminhos:
            if os.path.isdir(p) or p.lower().endswith(".pdf"):
                self._add(p)
                n += 1
        return f"{n} item(ns) na lista do índice — clique em “Atualizar o índice”."

    def _esvaziar(self):
        if messagebox.askyesno("Índice", "Apagar TODO o índice? (os PDFs não são mexidos; dá para refazer depois)",
                               parent=self.winfo_toplevel()):
            con = A.abrir_indice()
            try:
                A.esquecer(con)
            finally:
                con.close()
            self._atualizar_situacao()
            self._mostrar([])

    def _modelo_sem(self):
        mid = self.var_modelo_sem.get()
        return mid if mid in S.MODELOS else S.MODELO_PADRAO

    def _atualizar_situacao(self):
        try:
            con = A.abrir_indice()
            try:
                st = A.estatisticas(con)
                es = S.estado(con, self._modelo_sem())
            finally:
                con.close()
            quando = f" · atualizado em {st['quando']:%d/%m/%Y %H:%M}" if st["quando"] else ""
            self.var_situacao.set(f"{st['arquivos']} arquivo(s), {st['paginas']} página(s) no índice{quando}")
            nome = S.MODELOS[self._modelo_sem()]["nome"].split(" — ")[0]
            if not S.pronto(self._modelo_sem()):
                self.var_sem_estado.set("(modelo ainda não instalado)")
            elif es["arquivos"]:
                self.var_sem_estado.set(f"{nome}: {es['prontos']} de {es['arquivos']} arquivo(s) prontos")
            else:
                self.var_sem_estado.set(f"{nome}: pronto para usar")
        except Exception as e:
            self.var_situacao.set(f"(índice indisponível: {str(e)[:60]})")

    # ── busca por significado: modo, modelo e preparo ────────────────────────
    def _atualizar_modo(self):
        sig = self.var_modo.get() == "significado"
        if sig:
            self.lbl_dica.config(text=("Descreva com as suas palavras o que você procura, por exemplo: contrato de aluguel com multa por rescisão. "
                                       "Acha as páginas que tratam do assunto mesmo escritas de outro jeito. Quanto maior a “parecença”, mais "
                                       "perto do que você descreveu (compare as notas entre si: o que importa é a ordem)."))
            self.chk_prefixo.pack_forget()
            self.chk_misturar.pack(side="left")
        else:
            self.lbl_dica.config(text=("Várias palavras = todas na mesma página.  “frase exata” entre aspas.  -palavra exclui.  OU entre palavras = "
                                       "qualquer uma.  Não diferencia maiúsculas nem acentos (rescisao = rescisão)."))
            self.chk_misturar.pack_forget()
            self.chk_prefixo.pack(side="left")

    def _abrir_dialogo_modelo(self, ao_concluir=None):
        from modulos_central import ia_ui
        antes = self._modelo_sem()

        def depois():
            if self._modelo_sem() != antes:
                self._atualizar_situacao()
            if ao_concluir:
                ao_concluir()
        ia_ui.dialogo_semantica(self.winfo_toplevel(), self.var_modelo_sem, depois)

    def _escolher_modelo(self):
        self._abrir_dialogo_modelo(lambda: (self.var_semantica.set(True), self._atualizar_situacao()))

    def _ao_marcar_semantica(self):
        self._atualizar_situacao()
        if self.var_semantica.get() and not S.pronto(self._modelo_sem()):
            self.var_semantica.set(False)                       # só fica marcada depois que o modelo estiver instalado
            self._abrir_dialogo_modelo(lambda: (self.var_semantica.set(True), self._atualizar_situacao()))

    # ── indexar (em segundo plano) ───────────────────────────────────────────
    def _processar(self):
        self.btn_executar.config(state="disabled")
        try:
            if not self.pastas:
                self._log("⚠️ Adicione pelo menos uma pasta (＋ Pasta…).")
                return
            from modulos_central.nucleo import _achar_tesseract
            self._log("🔎 Lendo os PDFs das pastas… (o que não mudou desde a última vez é pulado)")
            con = A.abrir_indice()
            try:
                r = A.indexar(con, list(self.pastas), self.var_recursivo.get(), self.var_ocr.get(),
                              tesseract=_achar_tesseract() if self.var_ocr.get() else None, log=self._log,
                              cancelado=self._cancelado, progresso=lambda i, n: self._set_status(f"Arquivo {i}/{n}"))
            finally:
                con.close()
            self._log(f"✨ Índice atualizado — {r['novos']} novo(s), {r['atualizados']} atualizado(s), {r['iguais']} sem mudança, "
                      f"{r['removidos']} removido(s)" + (f", {r['erros']} com problema." if r["erros"] else "."))
            if self.var_semantica.get() and not self._cancelado():
                self._preparar_significado()
        finally:
            self.btn_executar.config(state="normal")
            try:
                self.after(0, self._atualizar_situacao)
            except Exception:
                pass

    def _preparar_significado(self):
        """Dá a cada página do índice o seu vetor de significado (só o que ainda não tem ou mudou). Roda no mesmo segundo plano do índice."""
        mid = self._modelo_sem()
        if not S.pronto(mid):
            self._log("⚠️ A busca por significado não está instalada: use “⚙ Modelo…” para baixar o modelo.")
            return
        con = A.abrir_indice()
        try:
            falta = len(S.pendentes(con, mid))
            if not falta:
                self._log("🧠 Significado: tudo já estava preparado.")
                return
            self._log(f"🧠 Preparando a busca por significado de {falta} arquivo(s)… (só a 1ª vez demora; roda em segundo plano e o que já ficou "
                      "pronto não se perde se você cancelar)")
            if mid != S.MODELO_PADRAO and falta > 20:
                self._log("   ⚠ Este modelo é cerca de 30 vezes mais lento que o “Rápido”. Se for demorar demais, cancele e troque em “⚙ Modelo…”.")
            vet = S.criar_vetorizador(mid, progresso=lambda t: self._set_status(str(t)))
            r = S.vetorizar(con, vet, log=self._log, cancelado=self._cancelado,
                            progresso=lambda i, n: self._set_status(f"Significado: arquivo {i}/{n}"))
            self._log(f"🧠 Significado preparado — {r['arquivos']} arquivo(s), {r['trechos']} trecho(s)"
                      + (f", {r['restantes']} ainda pendente(s)." if r["restantes"] else ".")
                      + (f" ({r['sem_texto']} sem texto: escaneados? marque o OCR e atualize.)" if r["sem_texto"] else ""))
        except Exception as e:
            self._log(f"⚠️ Não consegui preparar o significado: {e}")
        finally:
            con.close()

    # ── pesquisar ────────────────────────────────────────────────────────────
    def _pesquisar(self):
        termo = self.var_termo.get().strip()
        if not termo:
            return
        if self.var_modo.get() == "significado":
            self._pesquisar_significado(termo)
            return
        try:
            con = A.abrir_indice()
            try:
                if not A.estatisticas(con)["arquivos"]:
                    messagebox.showinfo("Pesquisar", "O índice está vazio. Adicione pastas e clique em “Atualizar o índice”.",
                                        parent=self.winfo_toplevel())
                    return
                achados = A.buscar(con, termo, self.var_prefixo.get(), self.pastas if self.var_so_pastas.get() else None)
            finally:
                con.close()
        except ValueError as e:
            messagebox.showinfo("Pesquisar", str(e), parent=self.winfo_toplevel())
            return
        except Exception as e:
            messagebox.showerror("Pesquisar", f"Não consegui pesquisar:\n{e}", parent=self.winfo_toplevel())
            return
        self._mostrar(achados)

    def _pesquisar_significado(self, termo):
        if self._buscando:
            return
        mid = self._modelo_sem()
        if not S.pronto(mid):
            if messagebox.askyesno("Pesquisar por significado", "A busca por significado usa um modelo pequeno que roda só no seu computador e "
                                   "precisa ser baixado uma vez.\n\nEscolher e instalar agora?", parent=self.winfo_toplevel()):
                self._abrir_dialogo_modelo(lambda: (self.var_semantica.set(True), self._atualizar_situacao(), self._pesquisar()))
            return
        try:
            con = A.abrir_indice()
            try:
                if not A.estatisticas(con)["arquivos"]:
                    messagebox.showinfo("Pesquisar", "O índice está vazio. Adicione pastas e clique em “Atualizar o índice”.",
                                        parent=self.winfo_toplevel())
                    return
                es = S.estado(con, mid)
            finally:
                con.close()
        except Exception as e:
            messagebox.showerror("Pesquisar", f"Não consegui abrir o índice:\n{e}", parent=self.winfo_toplevel())
            return
        if es["prontos"] == 0:
            if messagebox.askyesno("Pesquisar por significado", "Nenhum arquivo do índice foi preparado para a busca por significado ainda.\n\n"
                                   "Preparar agora? Roda em segundo plano e, na 1ª vez, pode levar alguns minutos (só o que mudar será refeito depois).",
                                   parent=self.winfo_toplevel()):
                self.var_semantica.set(True)
                self._iniciar_thread()
            return
        parcial = f"  (busca parcial: {es['prontos']} de {es['arquivos']} arquivos preparados; clique em “Atualizar o índice”)" if es["prontos"] < es["arquivos"] else ""
        pastas = list(self.pastas) if self.var_so_pastas.get() else None
        misturar = self.var_misturar.get()
        self._buscando = True
        self.btn_pesquisar.config(state="disabled")
        self.lbl_resultado.config(text="⏳ Procurando… (a 1ª pesquisa carrega o modelo e leva alguns segundos)")

        def trabalho():
            achados, erro = [], None
            try:
                con2 = A.abrir_indice()
                try:
                    vet = S.criar_vetorizador(mid)
                    achados = S.buscar(con2, vet, termo, pastas=pastas, misturar=misturar)
                finally:
                    con2.close()
            except Exception as e:
                erro = str(e)

            def fim():
                self._buscando = False
                try:
                    self.btn_pesquisar.config(state="normal")
                    if erro:
                        self.lbl_resultado.config(text="")
                        messagebox.showerror("Pesquisar por significado", f"Não consegui pesquisar:\n{erro}", parent=self.winfo_toplevel())
                        return
                    self._mostrar(achados, sufixo=parcial)
                except tk.TclError:
                    pass
            try:
                self.after(0, fim)
            except Exception:
                pass
        threading.Thread(target=trabalho, daemon=True).start()

    @staticmethod
    def _parecenca(pontos, mid):
        """Nota 0–100 da parecença. O cosseno cru fica espremido numa faixa estreita (ex.: 0,80–0,90 no e5), então é reescalado pelo piso e pelo
        teto típicos do modelo; serve para comparar resultados entre si."""
        if pontos is None:
            return "—"
        piso, teto = S.MODELOS[mid].get("piso", 0.0), S.MODELOS[mid].get("teto", 1.0)
        return f"{int(round(100 * max(0.0, min(1.0, (pontos - piso) / (teto - piso)))))}%"

    def _mostrar(self, achados, sufixo=""):
        self._achados = achados
        self.tv.delete(*self.tv.get_children())
        mid = self._modelo_sem()
        for i, a in enumerate(achados):
            sim = self._parecenca(a.get("pontos"), mid) if "pontos" in a else ""
            self.tv.insert("", "end", iid=str(i), values=(os.path.basename(a["caminho"]), a["pagina"], sim, a["trecho"]))
        arqs = len({a["caminho"] for a in achados})
        self.lbl_resultado.config(text=(f"{len(achados)} página(s) em {arqs} arquivo(s)" if achados else "Nada encontrado.") + sufixo)

    def _escolhidos(self, todos_se_nenhum=False):
        sel = [self._achados[int(i)] for i in self.tv.selection()]
        return sel or (list(self._achados) if todos_se_nenhum else [])

    def _um(self):
        sel = self._escolhidos()
        if not sel:
            messagebox.showinfo("Pesquisa", "Clique em um resultado da lista.", parent=self.winfo_toplevel())
            return None
        if not os.path.isfile(sel[0]["caminho"]):
            messagebox.showinfo("Pesquisa", "Esse arquivo não existe mais. Atualize o índice.", parent=self.winfo_toplevel())
            return None
        return sel[0]

    def _ver(self):
        a = self._um()
        if a:
            from mesa_visual import _visor_pdf
            _visor_pdf(self.winfo_toplevel(), a["caminho"], a["pagina"] - 1)

    def _abrir(self):
        a = self._um()
        if a:
            _abrir_no_windows(a["caminho"])

    def _pasta(self):
        a = self._um()
        if a:
            _mostrar_na_pasta(a["caminho"])

    def _no_editor(self):
        a = self._um()
        if not a:
            return
        app = self.winfo_toplevel()
        if hasattr(app, "_abrir_argumentos"):
            app._abrir_argumentos([a["caminho"]])

    def _extrair(self):
        achados = self._escolhidos(todos_se_nenhum=True)
        if not achados:
            messagebox.showinfo("Pesquisa", "Pesquise primeiro.", parent=self.winfo_toplevel())
            return
        destino = filedialog.asksaveasfilename(parent=self.winfo_toplevel(), defaultextension=".pdf",
                                               initialfile="paginas_achadas.pdf", filetypes=[("PDF", "*.pdf")])
        if not destino:
            return
        try:
            n = A.extrair_achados(achados, destino)
        except Exception as e:
            messagebox.showerror("Extrair", f"Não consegui:\n{e}", parent=self.winfo_toplevel())
            return
        if messagebox.askyesno("Extrair", f"{n} página(s) gravada(s) em:\n{destino}\n\nAbrir?", parent=self.winfo_toplevel()):
            _abrir_no_windows(destino)

    def obter_config(self) -> dict:
        return {"pastas": list(self.pastas), "recursivo": self.var_recursivo.get(), "ocr": self.var_ocr.get(),
                "termo": self.var_termo.get(), "prefixo": self.var_prefixo.get(), "so_pastas": self.var_so_pastas.get(),
                "semantica": self.var_semantica.get(), "modo": self.var_modo.get(), "misturar": self.var_misturar.get(),
                "modelo_semantica": self._modelo_sem()}

    def _pasta_destino_atual(self):
        return self.pastas[0] if self.pastas and os.path.isdir(self.pastas[0]) else ""


# ══════════════════════════════════════════════════════════════════════════════
#  2) COMPARAR PDFs
# ══════════════════════════════════════════════════════════════════════════════
class AbaComparar(AbaBase):
    """Mostra o que mudou entre duas versões de um documento PDF, Word ou Excel (qualquer combinação): lista o que saiu e o que
    entrou e gera um relatório (nos PDFs, também marca o texto)."""
    EXTS_ACEITAS = (".pdf", ".docx", ".xlsx", ".doc", ".xls")
    MULTI_ARQUIVOS = True

    def __init__(self, parent, config):
        super().__init__(parent)
        self.var_a = tk.StringVar(value=config.get("a", ""))
        self.var_b = tk.StringVar(value=config.get("b", ""))
        self.var_saida = tk.StringVar(value=config.get("saida", ""))
        self.var_caixa = tk.BooleanVar(value=config.get("caixa", False))
        self.var_pont = tk.BooleanVar(value=config.get("pontuacao", False))
        self._res = None
        self._criar_layout()

    def _criar_layout(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Os dois arquivos (PDF, Word ou Excel) ")
        frm.pack(fill="x", **self.pad)
        frm.columnconfigure(1, weight=1)
        for i, (rot, var) in enumerate((("A — versão ANTIGA:", self.var_a), ("B — versão NOVA:", self.var_b))):
            ttk.Label(frm, text=rot).grid(row=i, column=0, sticky="w", **self.pad)
            ttk.Entry(frm, textvariable=var).grid(row=i, column=1, sticky="ew", **self.pad)
            ttk.Button(frm, text="📄", width=3, command=lambda v=var: self._escolher(v)).grid(row=i, column=2, **self.pad)
        ttk.Button(frm, text="⇄ Trocar", command=self._trocar).grid(row=0, column=3, rowspan=2, padx=6)
        self._criar_linha_selecao(frm, "Pasta de saída (vazia = ao lado do B):", self.var_saida, 2)
        ttk.Label(frm, style="Suave.TLabel", wraplength=esc(780), justify="left", text=(
            "Dica: arraste os dois arquivos para a janela. Podem ser de tipos diferentes (ex.: a minuta em Word e o PDF assinado). "
            "Word: compara parágrafos e tabelas · Excel: compara célula a célula, com as fórmulas · PDF: compara o texto. "
            "No Editar PDF, segure Shift e clique em “Comparar arquivos” para usar o que está na mesa como A.")
                  ).grid(row=3, column=0, columnspan=4, sticky="w", padx=10, pady=(0, 6))
        op = ttk.Frame(frm)
        op.grid(row=4, column=0, columnspan=4, sticky="w", padx=10, pady=(0, 6))
        ttk.Checkbutton(op, text="Ignorar maiúsculas/minúsculas", variable=self.var_caixa).pack(side="left")
        ttk.Checkbutton(op, text="Ignorar pontuação", variable=self.var_pont).pack(side="left", padx=(14, 0))
        self.btn_executar = ttk.Button(self._conteudo, text="Comparar", command=self._iniciar_thread)
        self.btn_executar.pack(pady=6)
        self.lbl_resumo = ttk.Label(self._conteudo, text="", wraplength=esc(780), justify="left")
        self.lbl_resumo.pack(anchor="w", padx=10)
        fr, self.tv = _tabela(self._conteudo, [("n", "#"), ("tipo", "O que houve"), ("pag", "Onde"),
                                                 ("antes", "Antes (A)"), ("depois", "Depois (B)")], [34, 90, 130, 290, 290], altura=9)
        fr.pack(fill="both", expand=True, padx=10, pady=4)
        bt = ttk.Frame(self._conteudo)
        bt.pack(anchor="w", padx=10, pady=(0, 4))
        ttk.Button(bt, text="📑 Abrir o relatório", command=lambda: self._abrir_res(-1)).pack(side="left", padx=(0, 6))
        ttk.Button(bt, text="🟥 Abrir A marcado", command=lambda: self._abrir_res(0)).pack(side="left", padx=(0, 6))
        ttk.Button(bt, text="🟩 Abrir B marcado", command=lambda: self._abrir_res(1)).pack(side="left", padx=(0, 6))
        ttk.Button(bt, text="📊 Abrir a lista em Excel", command=lambda: self._abrir_res(2)).pack(side="left")
        self._criar_area_log(height=6)

    def _escolher(self, var):
        ini = os.path.dirname(var.get()) if var.get() else None
        p = filedialog.askopenfilename(parent=self.winfo_toplevel(), initialdir=ini if ini and os.path.isdir(ini) else None,
                                       filetypes=[("PDF, Word e Excel", "*.pdf *.docx *.doc *.xlsx *.xls"), ("PDF", "*.pdf"), ("Word", "*.docx *.doc"), ("Excel", "*.xlsx *.xls")])
        if p:
            var.set(p)

    def _trocar(self):
        a, b = self.var_a.get(), self.var_b.get()
        self.var_a.set(b)
        self.var_b.set(a)

    def aceita_arquivos(self):
        return True

    def receber_arquivos(self, caminhos):
        arqs = [p for p in caminhos if os.path.isfile(p) and CMP.tipo_de(p)]
        if not arqs:
            raise ValueError("Arraste dois arquivos PDF, Word (.docx) ou Excel (.xlsx): a versão antiga e a nova.")
        if len(arqs) >= 2:
            self.var_a.set(arqs[0])
            self.var_b.set(arqs[1])
            return "A e B prontos para comparar." + (" (usei os dois primeiros)" if len(arqs) > 2 else "")
        if not self.var_a.get().strip() or self.var_b.get().strip():
            self.var_a.set(arqs[0])
            return f"“{os.path.basename(arqs[0])}” é o A (antigo). Falta escolher o B."
        self.var_b.set(arqs[0])
        return f"“{os.path.basename(arqs[0])}” é o B (novo)."

    def _processar(self):
        self.btn_executar.config(state="disabled")
        try:
            a, b = self.var_a.get().strip(), self.var_b.get().strip()
            if not (os.path.isfile(a) and os.path.isfile(b)):
                self._log("❌ Escolha os dois arquivos (A e B).")
                return
            saida = self.var_saida.get().strip() or os.path.join(os.path.dirname(b), "Comparacao")
            self._log(f"🔎 Comparando…\n   A: {os.path.basename(a)}\n   B: {os.path.basename(b)}")
            try:
                res = CMP.comparar(a, b, saida, self.var_caixa.get(), self.var_pont.get(), self._log)
            except CMP.ErroComparacao as e:
                self._log(f"❌ {e}")
                return
            self._res = res
            if res["aviso"]:
                self._log("⚠ " + res["aviso"])
            self._log(f"✨ {len(res['mudancas'])} diferença(s) — {res['removidas']} {res['unidade']} saíram, "
                      f"{res['adicionadas']} entraram.\n   Arquivos em: {saida}")
            self.var_saida_usada = saida
            self.after(0, self._mostrar_res)
        except Exception as e:
            self._log(f"❌ Não consegui comparar: {e}")
        finally:
            self.btn_executar.config(state="normal")

    def _mostrar_res(self):
        res = self._res
        self.tv.delete(*self.tv.get_children())
        if not res:
            return
        nomes = {"alterado": "mudou", "removido": "saiu", "adicionado": "entrou"}
        for i, m in enumerate(res["mudancas"], 1):
            onde = " / ".join(x for x in (f"A {m['local_a']}" if m.get("local_a") else "", f"B {m['local_b']}" if m.get("local_b") else "") if x)
            self.tv.insert("", "end", values=(i, nomes[m["tipo"]], onde, m["antes"][:200], m["depois"][:200]))
        unidade = res.get("unidade", "palavra(s)")
        self.lbl_resumo.config(
            text=(f"{len(res['mudancas'])} diferença(s): {res['removidas']} {unidade} saíram, {res['adicionadas']} entraram." if res["mudancas"]
                  else "Nenhuma diferença entre os dois arquivos.") + (("  ⚠ " + res["aviso"]) if res["aviso"] else ""))

    def _abrir_res(self, qual):
        """qual: -1 relatório · 0 A marcado · 1 B marcado · 2 lista em Excel."""
        if not self._res:
            messagebox.showinfo("Comparar", "Compare primeiro.", parent=self.winfo_toplevel())
            return
        alvo = {-1: self._res["relatorio"], 0: self._res.get("marcado_a"), 1: self._res.get("marcado_b"), 2: self._res.get("lista")}.get(qual)
        if alvo and os.path.isfile(alvo):
            _abrir_no_windows(alvo)
        else:
            motivo = {0: "só PDF recebe marca-texto, e esse lado não é PDF (ou nada mudou nele)", 1: "só PDF recebe marca-texto, e esse lado não é PDF (ou nada mudou nele)",
                      2: "a lista em Excel só é feita quando um dos arquivos é Excel e há diferenças"}.get(qual, "ele não foi criado")
            messagebox.showinfo("Comparar", f"Esse arquivo não foi criado: {motivo}.", parent=self.winfo_toplevel())

    def obter_config(self) -> dict:
        return {"a": self.var_a.get(), "b": self.var_b.get(), "saida": self.var_saida.get(),
                "caixa": self.var_caixa.get(), "pontuacao": self.var_pont.get()}

    def _pasta_destino_atual(self):
        return self.var_saida.get().strip() or getattr(self, "var_saida_usada", "")


# ══════════════════════════════════════════════════════════════════════════════
#  3) FORMULÁRIOS
# ══════════════════════════════════════════════════════════════════════════════
_TIPOS_MARCA = ("caixa de seleção", "opção única")


class AbaPreencherForm(AbaBase):
    """Lê os campos de um PDF de formulário, deixa preencher na tela ou gera um PDF por linha de uma planilha."""
    EXTS_ACEITAS = (".pdf",)

    def __init__(self, parent, config):
        super().__init__(parent)
        self.var_entrada = tk.StringVar(value=config.get("entrada", ""))
        self.var_saida = tk.StringVar(value=config.get("saida", ""))
        self.var_achatar = tk.BooleanVar(value=config.get("achatar", False))
        self.var_planilha = tk.StringVar(value=config.get("planilha", ""))
        self.var_col_nome = tk.StringVar(value=config.get("col_nome", ""))
        self.var_valor = tk.StringVar()
        self.var_marca = tk.BooleanVar()
        self.campos = []                    # dicts de A.listar_campos, com "novo" (valor digitado)
        self._criar_layout()
        if os.path.isfile(self.var_entrada.get()):
            self.after(300, self._ler_campos)

    def _criar_layout(self):
        frm = ttk.LabelFrame(self._conteudo, text=" 1) O formulário (PDF com campos para preencher) ")
        frm.pack(fill="x", **self.pad)
        frm.columnconfigure(1, weight=1)
        ttk.Label(frm, text="PDF:").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_entrada).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(frm, text="📄", width=3, command=self._escolher).grid(row=0, column=2, **self.pad)
        ttk.Button(frm, text="Ler os campos", command=self._ler_campos).grid(row=0, column=3, **self.pad)
        self._criar_linha_selecao(frm, "Pasta de saída (vazia = ao lado):", self.var_saida, 1)

        pre = ttk.LabelFrame(self._conteudo, text=" 2) Preencher na tela ")
        pre.pack(fill="both", expand=True, **self.pad)
        fr, self.tv = _tabela(pre, [("nome", "Campo"), ("tipo", "Tipo"), ("pag", "Pág."), ("valor", "Valor")], [250, 120, 50, 330], altura=8)
        fr.pack(fill="both", expand=True, padx=10, pady=(8, 4))
        self.tv.bind("<<TreeviewSelect>>", lambda _e: self._selecionou())
        ed = ttk.Frame(pre)
        ed.pack(fill="x", padx=10, pady=2)
        self.lbl_campo = ttk.Label(ed, text="Escolha um campo na lista", width=34)
        self.lbl_campo.pack(side="left")
        self.slot = ttk.Frame(ed)
        self.slot.pack(side="left", padx=6)
        self.ent = ttk.Entry(self.slot, textvariable=self.var_valor, width=40)
        self.cmb = ttk.Combobox(self.slot, textvariable=self.var_valor, width=38)
        self.chk = ttk.Checkbutton(self.slot, text="Marcado", variable=self.var_marca)
        ttk.Button(ed, text="Aplicar", command=self._aplicar_campo).pack(side="left")
        self.ent.bind("<Return>", lambda _e: self._aplicar_campo())
        lin = ttk.Frame(pre)
        lin.pack(fill="x", padx=10, pady=(4, 8))
        ttk.Checkbutton(lin, text="Achatar ao salvar (depois não dá mais para editar os campos)", variable=self.var_achatar).pack(side="left")
        ttk.Button(lin, text="💾 Salvar o PDF preenchido", command=self._salvar_unico).pack(side="right")

        lote = ttk.LabelFrame(self._conteudo, text=" 3) Preencher vários de uma vez, com uma planilha ")
        lote.pack(fill="x", **self.pad)
        lote.columnconfigure(1, weight=1)
        ttk.Label(lote, text="Planilha (.xlsx / .csv):").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(lote, textvariable=self.var_planilha).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(lote, text="📄", width=3, command=self._escolher_planilha).grid(row=0, column=2, **self.pad)
        ttk.Label(lote, text="Nome de cada arquivo:").grid(row=1, column=0, sticky="w", **self.pad)
        self.cmb_col = ttk.Combobox(lote, textvariable=self.var_col_nome, state="readonly", width=40)
        self.cmb_col.grid(row=1, column=1, sticky="w", **self.pad)
        ttk.Label(lote, style="Suave.TLabel", wraplength=esc(780), justify="left", text=(
            "A 1ª linha da planilha tem os nomes das colunas; cada coluna com o MESMO NOME de um campo preenche esse campo "
            "(não diferencia maiúsculas nem acentos). Sai um PDF por linha. “Achatar” acima também vale aqui.")).grid(
            row=2, column=0, columnspan=3, sticky="w", padx=10)
        self.btn_executar = ttk.Button(lote, text="Gerar um PDF por linha da planilha", command=self._iniciar_thread)
        self.btn_executar.grid(row=3, column=0, columnspan=3, pady=8)
        self._criar_area_log(height=6)
        if os.path.isfile(self.var_planilha.get()):
            self._ler_colunas()

    # ── campos ───────────────────────────────────────────────────────────────
    def _escolher(self):
        p = filedialog.askopenfilename(parent=self.winfo_toplevel(), filetypes=[("PDF", "*.pdf")])
        if p:
            self.var_entrada.set(p)
            self._ler_campos()

    def _apos_receber(self):
        self.after(100, self._ler_campos)

    def _ler_campos(self):
        self.tv.delete(*self.tv.get_children())
        self.campos = []
        cam = self.var_entrada.get().strip()
        if not os.path.isfile(cam):
            return
        try:
            with fitz.open(cam) as d:
                self.campos = A.listar_campos(d)
        except Exception as e:
            messagebox.showerror("Formulário", f"Não consegui abrir o PDF:\n{e}", parent=self.winfo_toplevel())
            return
        for c in self.campos:
            c["novo"] = c["valor"]
        self._redesenhar()
        if not self.campos:
            self._log("⚠ Esse PDF não tem campos de formulário para preencher. (Se for só um papel escaneado, use o Editar PDF → ✍ Anotar "
                      "para escrever por cima.)")
        else:
            self._log(f"📋 {len(self.campos)} campo(s) encontrado(s).")

    def _redesenhar(self, manter=None):
        self.tv.delete(*self.tv.get_children())
        for i, c in enumerate(self.campos):
            self.tv.insert("", "end", iid=str(i), values=(c["nome"], c["tipo"], c["pagina"], c["novo"]))
        if manter is not None and str(manter) in self.tv.get_children():
            self.tv.selection_set(str(manter))

    def _atual(self):
        sel = self.tv.selection()
        return (int(sel[0]), self.campos[int(sel[0])]) if sel else (None, None)

    def _selecionou(self):
        _i, c = self._atual()
        for w in (self.ent, self.cmb, self.chk):
            w.pack_forget()
        if c is None:
            return
        self.lbl_campo.config(text=f"{c['nome']}  ({c['tipo']})"[:60])
        if c["tipo"] in _TIPOS_MARCA:
            self.var_marca.set(c["novo"] not in ("", "Off"))
            self.chk.pack(side="left")
        elif c["opcoes"] and c["tipo"] in ("lista suspensa", "lista"):
            self.cmb.configure(values=c["opcoes"])
            self.var_valor.set(c["novo"])
            self.cmb.pack(side="left")
        else:
            self.var_valor.set(c["novo"])
            self.ent.pack(side="left")

    def _aplicar_campo(self):
        i, c = self._atual()
        if c is None:
            return
        if c["tipo"] in _TIPOS_MARCA:
            c["novo"] = "Sim" if self.var_marca.get() else ""
        else:
            c["novo"] = self.var_valor.get()
        self._redesenhar(i)

    def _salvar_unico(self):
        cam = self.var_entrada.get().strip()
        if not (os.path.isfile(cam) and self.campos):
            messagebox.showinfo("Formulário", "Escolha um PDF com campos e preencha.", parent=self.winfo_toplevel())
            return
        _i, c = self._atual()                                      # o que está digitado e ainda não foi aplicado
        if c is not None and c["tipo"] not in _TIPOS_MARCA and self.var_valor.get() != c["novo"]:
            self._aplicar_campo()
        valores = {c["nome"]: c["novo"] for c in self.campos}
        pasta = self.var_saida.get().strip() or os.path.dirname(cam)
        os.makedirs(pasta, exist_ok=True)
        destino = A._livre(os.path.join(pasta, os.path.splitext(os.path.basename(cam))[0] + "_preenchido.pdf"))
        try:
            feitos, _faltou = A.preencher(cam, destino, valores, self.var_achatar.get())
        except Exception as e:
            messagebox.showerror("Formulário", f"Não consegui salvar:\n{e}", parent=self.winfo_toplevel())
            return
        self._log(f"✓ {os.path.basename(destino)} — {len(feitos)} campo(s) preenchido(s)" + (" e achatado" if self.var_achatar.get() else ""))
        if messagebox.askyesno("Formulário", f"Salvo:\n{destino}\n\nAbrir?", parent=self.winfo_toplevel()):
            _abrir_no_windows(destino)

    # ── lote ─────────────────────────────────────────────────────────────────
    def _escolher_planilha(self):
        p = filedialog.askopenfilename(parent=self.winfo_toplevel(),
                                       filetypes=[("Planilha", "*.xlsx *.xlsm *.xls *.csv"), ("Todos", "*.*")])
        if p:
            self.var_planilha.set(p)
            self._ler_colunas()

    def _ler_colunas(self):
        try:
            cols, _linhas = A.ler_planilha(self.var_planilha.get())
        except Exception as e:
            self._log(f"❌ Não consegui ler a planilha: {e}")
            return
        self.cmb_col.configure(values=["(numerar: modelo_001, modelo_002…)"] + cols)
        if self.var_col_nome.get() not in cols:
            self.var_col_nome.set(cols[0] if cols else "")

    def _processar(self):
        self.btn_executar.config(state="disabled")
        try:
            modelo, plan = self.var_entrada.get().strip(), self.var_planilha.get().strip()
            if not (os.path.isfile(modelo) and os.path.isfile(plan)):
                self._log("❌ Escolha o PDF do formulário e a planilha.")
                return
            pasta = self.var_saida.get().strip() or os.path.join(os.path.dirname(modelo), "Preenchidos")
            col = self.var_col_nome.get()
            col = col if col and not col.startswith("(") else None
            self._log("📝 Gerando os PDFs…")
            ger = A.preencher_em_lote(modelo, plan, pasta, col, self.var_achatar.get(), self._log, self._cancelado)
            for g in ger[:30]:
                self._log(f"   ✓ {os.path.basename(g)}")
            self._log(f"✨ {len(ger)} PDF(s) em {pasta}")
            self.var_saida_usada = pasta
        except Exception as e:
            self._log(f"❌ {e}")
        finally:
            self.btn_executar.config(state="normal")

    def obter_config(self) -> dict:
        return {"entrada": self.var_entrada.get(), "saida": self.var_saida.get(), "achatar": self.var_achatar.get(),
                "planilha": self.var_planilha.get(), "col_nome": self.var_col_nome.get()}

    def _pasta_destino_atual(self):
        return self.var_saida.get().strip() or getattr(self, "var_saida_usada", "") or os.path.dirname(self.var_entrada.get())


class AbaAchatar(AbaPDFLote):
    """Transforma campos de formulário e comentários em conteúdo fixo da página (o PDF deixa de ser editável)."""
    SUFIXO_PADRAO = "_achatado"
    TEXTO_BOTAO = "Achatar os PDFs"

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_campos = tk.BooleanVar(value=config.get("campos", True))
        self.var_coment = tk.BooleanVar(value=config.get("comentarios", True))
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" O que achatar ")
        frm.pack(fill="x", **self.pad)
        ttk.Checkbutton(frm, text="Campos de formulário preenchidos (viram texto fixo na página)", variable=self.var_campos).grid(
            row=0, column=0, sticky="w", **self.pad)
        ttk.Checkbutton(frm, text="Comentários, carimbos e marcações (viram parte da página)", variable=self.var_coment).grid(
            row=1, column=0, sticky="w", **self.pad)
        ttk.Label(frm, style="Suave.TLabel", wraplength=esc(780), justify="left", text=(
            "Serve para travar um formulário já preenchido antes de enviar, ou para garantir que as marcações apareçam em qualquer leitor de PDF. "
            "O texto das páginas continua pesquisável.")).grid(row=2, column=0, sticky="w", padx=10, pady=(0, 6))
        self._botao_e_log()

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"campos": self.var_campos.get(), "comentarios": self.var_coment.get()})
        return d

    def _preparar(self, nomes):
        if not (self.var_campos.get() or self.var_coment.get()):
            self._log("⚠️ Marque pelo menos uma opção.")
            return False
        return True

    def _tratar(self, caminho, nome):
        saida = self._caminho_saida(nome)
        n = A.achatar(caminho, saida, self.var_campos.get(), self.var_coment.get())
        self._log(f"   ✓ {os.path.basename(saida)}" + (f" — {n} campo(s) achatado(s)" if self.var_campos.get() else ""))
