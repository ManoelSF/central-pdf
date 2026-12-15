# -*- coding: utf-8 -*-
"""ENVIAR PARA AS PASTAS: o mapa de pastas (janela para montar) e a ferramenta que envia cada arquivo para a pasta da pessoa certa.
A lógica (regras de nome, achar o dono, planejar o destino) fica em mapa_pastas.py."""
import copy
import filecmp
import json
import os
import re
import shutil
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

import mapa_pastas as M
from modulos_central.nucleo import AbaBase, PALETA, caminhos
from tema_central import esc

PESSOA_EXEMPLO = {"nome": "Maria da Silva", "codigo": "1234", "cargo": "Analista", "admissao": "01-03-2024"}


class _QualquerExtensao:
    """Para o arrastar-e-soltar: esta ferramenta aceita qualquer tipo de arquivo."""

    def __contains__(self, _item):
        return True


# ══════════════════════════════════════════════════════════════════════════════
#  JANELA DO MAPA DE PASTAS
# ══════════════════════════════════════════════════════════════════════════════
def _achar_no(mapa, id_):
    """(no, lista_onde_ele_esta) ou (None, None)."""
    def busca(lista):
        for n in lista:
            if n["id"] == id_:
                return n, lista
            achou = busca(n.get("filhos", []))
            if achou[0]:
                return achou
        return None, None
    return busca(mapa["raizes"])


def _cadeia_de(mapa, id_):
    for cadeia in M.percorrer(mapa):
        if cadeia[-1]["id"] == id_:
            return cadeia
    return []


def exemplo_de_caminho(cadeia):
    """Caminho de exemplo para o nó (com 'Maria da Silva' no lugar da pasta da pessoa)."""
    if not cadeia:
        return ""
    partes = [(cadeia[0].get("caminho") or "(escolha a pasta principal)").rstrip("/\\")]
    for no in cadeia[1:]:
        partes.append(M.preencher(no.get("padrao") or "{nome}", PESSOA_EXEMPLO) if no["tipo"] == "pessoa" else (no.get("nome") or "?"))
    return "\\".join(partes)


def _dialogo_padrao(master, inicial="{nome}"):
    """Pergunta como se chama a pasta de cada pessoa. Devolve o padrão ou None."""
    win = tk.Toplevel(master)
    win.title("Nome da pasta de cada pessoa")
    win.transient(master)
    win.resizable(False, False)
    ttk.Label(win, text="Como se chama a pasta de cada pessoa?", style="Titulo.TLabel").pack(anchor="w", padx=18, pady=(14, 2))
    ttk.Label(win, text="Escolha um modelo ou escreva o seu. Use {nome} e, se quiser, {codigo} (e {cargo}, {admissao}).",
              style="Sub.TLabel", wraplength=esc(470), justify="left").pack(anchor="w", padx=18)
    v = tk.StringVar(value=inicial)
    cb = ttk.Combobox(win, textvariable=v, values=M.PADROES_PRONTOS, width=40)
    cb.pack(anchor="w", padx=18, pady=(10, 2))
    lbl = ttk.Label(win, text="", wraplength=esc(470), justify="left")
    lbl.pack(anchor="w", padx=18, pady=(2, 0))
    resultado = {"v": None}

    def atualizar(*_):
        erro = M.padrao_valido(v.get())
        if erro:
            lbl.config(text="⚠ " + erro, foreground=PALETA["erro"])
        else:
            lbl.config(text=f"Exemplo:  {M.preencher(v.get(), PESSOA_EXEMPLO)}      (para Maria da Silva, código 1234)", foreground=PALETA["ok"])
    v.trace_add("write", atualizar)
    atualizar()

    def ok():
        if M.padrao_valido(v.get()):
            return
        resultado["v"] = v.get().strip()
        win.destroy()
    rod = ttk.Frame(win)
    rod.pack(fill="x", padx=18, pady=(12, 14))
    ttk.Button(rod, text="OK", style="Accent.TButton", command=ok).pack(side="right")
    ttk.Button(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=8)
    win.bind("<Return>", lambda e: ok())
    win.bind("<Escape>", lambda e: win.destroy())
    cb.focus_set()
    win.grab_set()
    win.wait_window()
    return resultado["v"]


def dialogo_mapa(master, ao_salvar=None, abrir_ia=False):
    """Janela para montar o mapa de pastas (árvore)."""
    mapa = copy.deepcopy(M.carregar_mapa())
    win = tk.Toplevel(master)
    win.title("Mapa de pastas")
    win.transient(master)
    win.geometry(f"{esc(1000)}x{min(esc(660), max(esc(520), win.winfo_screenheight() - 110))}")
    win.minsize(esc(820), esc(480))

    rod = ttk.Frame(win)
    rod.pack(side="bottom", fill="x", padx=16, pady=(6, 12))
    ttk.Label(win, text="Mapa de pastas", style="Titulo.TLabel").pack(anchor="w", padx=18, pady=(14, 0))
    ttk.Label(win, text="Diga ao programa onde ficam as pastas da rede. Comece por uma pasta principal; dentro dela, acrescente as subpastas e a "
                        "“pasta de cada pessoa” (a que tem o nome da pessoa). Dica: use 📂 Importar da rede para o programa descobrir sozinho "
                        "a partir de uma pasta que já existe.", style="Sub.TLabel", wraplength=esc(950), justify="left").pack(anchor="w", padx=18, pady=(0, 8))

    corpo = ttk.Frame(win)
    corpo.pack(fill="both", expand=True, padx=16)
    esq = ttk.Frame(corpo)
    esq.pack(side="left", fill="both", expand=True)
    tv = ttk.Treeview(esq, columns=("tipo", "estado"), selectmode="browse")
    tv.heading("#0", text="Pasta")
    tv.heading("tipo", text="O que é")
    tv.heading("estado", text="Na rede")
    tv.column("#0", width=esc(420))
    tv.column("tipo", width=esc(190), stretch=False)
    tv.column("estado", width=esc(110), stretch=False, anchor="center")
    sb = ttk.Scrollbar(esq, orient="vertical", command=tv.yview)
    tv.configure(yscrollcommand=sb.set)
    tv.pack(side="left", fill="both", expand=True)
    sb.pack(side="left", fill="y")
    lbl_ex = ttk.Label(win, text="", style="Suave.TLabel", wraplength=esc(950), justify="left")
    lbl_ex.pack(anchor="w", padx=18, pady=(6, 0))

    dir_ = ttk.Frame(corpo)
    dir_.pack(side="left", fill="y", padx=(12, 0))

    def estado_de(cadeia):
        i = M.indice_pessoa(cadeia)
        if i is not None and cadeia[-1]["tipo"] == "pessoa":
            base = M.pasta_base(cadeia, i)
            return "✔" if os.path.isdir(base) else "❌ não achei"
        if i is not None:
            return "—"
        caminho = (cadeia[0].get("caminho") or "")
        for no in cadeia[1:]:
            caminho = os.path.join(caminho, M.nome_seguro(no.get("nome", "")))
        return "✔" if caminho and os.path.isdir(caminho) else "❌ não achei"

    def preencher_arvore(selecionar=None):
        antes = set(_todos(tv))
        aberto = {i for i in antes if tv.item(i, "open")}
        tv.delete(*tv.get_children())

        def insere(no, pai, acima):
            cadeia = acima + [no]
            tipo = "uma pasta por pessoa" if no["tipo"] == "pessoa" else ("pasta principal" if not acima else "subpasta")
            detalhe = f"   [{no.get('caminho')}]" if not acima else ""
            texto = (M.rotulo_no(no) if no["tipo"] != "pessoa" else f"👤 Pasta de cada pessoa  “{no.get('padrao') or '{nome}'}”") + (detalhe if not acima else "")
            tv.insert(pai, "end", iid=no["id"], text=texto, values=(tipo, estado_de(cadeia)), open=(no["id"] in aberto or no["id"] not in antes))
            for f in no.get("filhos", []):
                insere(f, no["id"], cadeia)
        for raiz in mapa["raizes"]:
            insere(raiz, "", [])
        if selecionar and tv.exists(selecionar):
            tv.selection_set(selecionar)
            tv.see(selecionar)
        mostrar_exemplo()

    def _todos(arvore, pai=""):
        for i in arvore.get_children(pai):
            yield i
            yield from _todos(arvore, i)

    def selecionado():
        sel = tv.selection()
        return _achar_no(mapa, sel[0]) if sel else (None, None)

    def mostrar_exemplo(*_):
        no, _l = selecionado()
        lbl_ex.config(text=("Exemplo de caminho:   " + exemplo_de_caminho(_cadeia_de(mapa, no["id"]))) if no else
                      ("Comece clicando em “➕ Pasta principal…” ou em “📂 Importar da rede…”." if not mapa["raizes"] else ""))
    tv.bind("<<TreeviewSelect>>", mostrar_exemplo)

    def add_raiz():
        pasta = filedialog.askdirectory(parent=win, title="Pasta principal (ex.: a pasta dos prontuários)")
        if not pasta:
            return
        nome = simpledialog.askstring("Pasta principal", "Nome para esta pasta no mapa:", initialvalue=os.path.basename(pasta.rstrip("/\\")) or pasta, parent=win)
        if not nome:
            return
        no = M.novo_no("fixa", nome=nome.strip(), caminho=pasta)
        mapa["raizes"].append(no)
        preencher_arvore(no["id"])

    def add_sub():
        no, _l = selecionado()
        if not no:
            messagebox.showinfo("Mapa de pastas", "Selecione a pasta onde a subpasta vai ficar.", parent=win)
            return
        nome = simpledialog.askstring("Subpasta", "Nome da subpasta:", parent=win)
        if not nome or not nome.strip():
            return
        f = M.novo_no("fixa", nome=nome.strip())
        no["filhos"].append(f)
        preencher_arvore(f["id"])

    def add_pessoa():
        no, _l = selecionado()
        if not no or no["tipo"] == "pessoa":
            messagebox.showinfo("Mapa de pastas", "Selecione a pasta onde ficam as pastas das pessoas (ex.: “Ativos”).", parent=win)
            return
        if any(f["tipo"] == "pessoa" for f in no["filhos"]):
            messagebox.showinfo("Mapa de pastas", "Essa pasta já tem a “pasta de cada pessoa”.", parent=win)
            return
        padrao = _dialogo_padrao(win)
        if not padrao:
            return
        p = M.novo_no("pessoa", padrao=padrao)
        no["filhos"].append(p)
        preencher_arvore(p["id"])

    def editar(_e=None):
        no, _l = selecionado()
        if not no:
            return
        if no["tipo"] == "pessoa":
            padrao = _dialogo_padrao(win, no.get("padrao") or "{nome}")
            if padrao:
                no["padrao"] = padrao
        else:
            nome = simpledialog.askstring("Renomear", "Nome da pasta:", initialvalue=no.get("nome", ""), parent=win)
            if nome and nome.strip():
                no["nome"] = nome.strip()
            if not _cadeia_de(mapa, no["id"])[1:]:                       # pasta principal: também pode trocar o caminho
                if messagebox.askyesno("Pasta principal", "Trocar também a pasta na rede (caminho)?", parent=win):
                    pasta = filedialog.askdirectory(parent=win, initialdir=no.get("caminho") or None)
                    if pasta:
                        no["caminho"] = pasta
        preencher_arvore(no["id"])
    tv.bind("<Double-1>", editar)

    def mover(delta):
        no, lista = selecionado()
        if not no:
            return
        i = lista.index(no)
        j = i + delta
        if 0 <= j < len(lista):
            lista[i], lista[j] = lista[j], lista[i]
            preencher_arvore(no["id"])

    def remover(_e=None):
        no, lista = selecionado()
        if not no:
            return
        n = sum(1 for _ in M.percorrer({"raizes": [no]}))
        if not messagebox.askyesno("Remover do mapa", f"Remover “{M.rotulo_no(no)}”" + (f" e as {n - 1} pasta(s) dentro dela" if n > 1 else "") +
                                   " do MAPA?\n\n(As pastas na rede NÃO são apagadas.)", parent=win):
            return
        lista.remove(no)
        preencher_arvore()
    tv.bind("<Delete>", remover)

    def importar():
        pasta = filedialog.askdirectory(parent=win, title="Escolha uma pasta que já existe na rede")
        if not pasta:
            return
        subs = M._subpastas(pasta)
        nome_pasta = os.path.basename(pasta.rstrip("/\\")) or pasta
        resp = messagebox.askyesnocancel(
            "Importar da rede",
            f"A pasta “{nome_pasta}” tem {len(subs)} subpasta(s).\n\n"
            "Dentro dela, cada subpasta é de UMA PESSOA (o nome da subpasta é o nome da pessoa)?\n\n"
            "SIM = sim, são pastas de pessoas (o programa descobre o padrão do nome e as subpastas que elas têm em comum).\n"
            "NÃO = não, são só subpastas comuns.", parent=win)
        if resp is None:
            return
        no = M.importar_da_rede(pasta, pessoas_dentro=bool(resp))
        existente = next((r for r in mapa["raizes"] if os.path.normcase(r.get("caminho", "")) == os.path.normcase(pasta)), None)
        if existente:
            if not messagebox.askyesno("Importar da rede", "Essa pasta já está no mapa. Substituir pelo que foi lido agora?", parent=win):
                return
            mapa["raizes"].remove(existente)
        mapa["raizes"].append(no)
        preencher_arvore(no["id"])
        extra = ""
        for f in no["filhos"]:
            if f["tipo"] == "pessoa":
                extra = (f"\nPadrão do nome das pastas: {f['padrao']}\nSubpastas encontradas em comum: "
                         + (", ".join(x["nome"] for x in f["filhos"]) or "(nenhuma)"))
        messagebox.showinfo("Importar da rede", "Pronto: confira a árvore e ajuste o que quiser." + extra, parent=win)

    def exportar():
        arq = filedialog.asksaveasfilename(parent=win, title="Exportar o mapa", defaultextension=".json", initialfile="mapa_de_pastas.json",
                                           filetypes=[("Mapa de pastas", "*.json")])
        if arq and M.salvar_mapa(mapa, arq):
            messagebox.showinfo("Mapa de pastas", "Mapa exportado. Quem receber importa em “⬆ Importar arquivo…” "
                                "(os caminhos precisam existir no computador dele).", parent=win)

    def importar_arquivo():
        arq = filedialog.askopenfilename(parent=win, title="Importar um mapa", filetypes=[("Mapa de pastas", "*.json"), ("Todos", "*.*")])
        if not arq:
            return
        novo = M.carregar_mapa(arq)
        if not novo["raizes"]:
            messagebox.showwarning("Mapa de pastas", "Esse arquivo não tem um mapa válido.", parent=win)
            return
        if mapa["raizes"] and not messagebox.askyesno("Mapa de pastas", "Substituir o mapa atual pelo do arquivo?", parent=win):
            return
        mapa["raizes"] = novo["raizes"]
        preencher_arvore()

    def com_ia():
        """Assistente de IA local (opcional): monta o mapa a partir de uma descrição; a pessoa confere antes de entrar."""
        from modulos_central import ia_ui

        def pronto(nos):
            for no in nos:
                existente = next((r for r in mapa["raizes"] if (r.get("caminho") or "") and
                                  os.path.normcase(r.get("caminho", "")) == os.path.normcase(no.get("caminho", ""))), None)
                if existente:
                    mapa["raizes"].remove(existente)
                mapa["raizes"].append(no)
            preencher_arvore(nos[0]["id"])
        ia_ui.assistente_mapa(win, pronto)

    botoes = (("➕ Pasta principal…", add_raiz), ("➕ Subpasta", add_sub), ("👤 Pasta de cada pessoa", add_pessoa), None,
              ("✏ Renomear / editar", editar), ("⬆ Subir", lambda: mover(-1)), ("⬇ Descer", lambda: mover(+1)), ("🗑 Remover", remover), None,
              ("📂 Importar da rede…", importar), ("✨ Montar com IA…", com_ia), ("⬇ Exportar mapa…", exportar), ("⬆ Importar arquivo…", importar_arquivo))
    for b in botoes:
        if b is None:
            ttk.Separator(dir_).pack(fill="x", pady=6)
        else:
            ttk.Button(dir_, text=b[0], command=b[1]).pack(fill="x", pady=2)

    def salvar():
        sem_nome = [n for c in M.percorrer(mapa) for n in [c[-1]] if n["tipo"] == "fixa" and not (n.get("nome") or "").strip()]
        if sem_nome or any(not (r.get("caminho") or "").strip() for r in mapa["raizes"]):
            messagebox.showwarning("Mapa de pastas", "Há pasta sem nome ou pasta principal sem caminho. Complete antes de salvar.", parent=win)
            return
        if not M.salvar_mapa(mapa):
            messagebox.showerror("Mapa de pastas", "Não consegui gravar o mapa.", parent=win)
            return
        win.destroy()
        if ao_salvar:
            ao_salvar()
    ttk.Button(rod, text="Salvar mapa", style="Accent.TButton", command=salvar).pack(side="right")
    ttk.Button(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=8)
    win.bind("<Escape>", lambda e: win.destroy())
    preencher_arvore()
    win.grab_set()
    if abrir_ia:                              # veio da aba “IA no programa”: já abre o assistente por cima do mapa
        win.after(150, com_ia)
    return win


# ══════════════════════════════════════════════════════════════════════════════
#  FERRAMENTA: ENVIAR PARA AS PASTAS
# ══════════════════════════════════════════════════════════════════════════════
class AbaEnviarPastas(AbaBase):
    """Envia cada arquivo para a pasta da pessoa certa (ou para uma pasta fixa), seguindo o mapa de pastas.
    O dono é achado pelo nome do arquivo, comparando com as pastas que já existem e com o cadastro. “Conferir” não mexe em nada;
    “Enviar” move/copia e dá para desfazer; nunca sobrescreve."""

    EXTS_ACEITAS = _QualquerExtensao()
    MULTI_ARQUIVOS = True

    def __init__(self, parent, config, var_planilha_global=None):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        self.var_planilha = var_planilha_global if var_planilha_global is not None else tk.StringVar(value="")
        self.var_entrada = tk.StringVar(value=config.get("entrada", ""))
        self.var_destino = tk.StringVar(value="")
        self._destino_id = config.get("destino_id", "")
        self.var_acao = tk.StringVar(value=config.get("acao", "mover"))
        self.var_criar_pessoa = tk.BooleanVar(value=config.get("criar_pessoa", True))
        self.var_criar_sub = tk.BooleanVar(value=config.get("criar_sub", True))
        self.var_bloquear = tk.BooleanVar(value=config.get("bloquear", True))
        self.var_duvidosos = tk.BooleanVar(value=False)                  # nunca salvo: achados duvidosos pedem confirmação a cada vez
        self.var_prefixo = tk.StringVar(value=config.get("prefixo", ""))
        self.var_pasta_abrir = tk.StringVar(value="")
        self._so_conferir = False
        self._destinos = []
        self._criar_layout()
        self._recarregar_destinos()

    def abrir_mapa(self, com_ia=False):
        return dialogo_mapa(self.winfo_toplevel(), ao_salvar=self._recarregar_destinos, abrir_ia=com_ia)

    # ── interface ────────────────────────────────────────────────────────────
    def _criar_layout(self):
        f1 = ttk.LabelFrame(self._conteudo, text=" 1) O que enviar ")
        f1.pack(fill="x", **self.pad)
        ttk.Label(f1, text="Arquivos (pasta ou arquivos):").grid(row=0, column=0, sticky="w", **self.pad)
        ttk.Entry(f1, textvariable=self.var_entrada, width=60).grid(row=0, column=1, sticky="ew", **self.pad)
        ttk.Button(f1, text="…", width=3, command=lambda: self.var_entrada.set(filedialog.askdirectory() or self.var_entrada.get())).grid(row=0, column=2, **self.pad)
        b = ttk.Button(f1, text="📄", width=3, command=self._escolher_arquivos)
        b.grid(row=0, column=3, **self.pad)
        self._tooltip(b, "Escolher arquivos específicos (um ou vários) só nesta execução. Também dá para arrastar os arquivos para a janela.")
        f1.columnconfigure(1, weight=1)

        f2 = ttk.LabelFrame(self._conteudo, text=" 2) Para onde ")
        f2.pack(fill="x", **self.pad)
        self.cb_destino = ttk.Combobox(f2, textvariable=self.var_destino, state="readonly", width=70)
        self.cb_destino.grid(row=0, column=0, sticky="ew", **self.pad)
        self.cb_destino.bind("<<ComboboxSelected>>", lambda e: self._escolheu_destino())
        ttk.Button(f2, text="🗂 Mapa de pastas…", command=self.abrir_mapa).grid(row=0, column=1, **self.pad)
        self.lbl_mapa = ttk.Label(f2, text="", style="Suave.TLabel", wraplength=esc(900), justify="left")
        self.lbl_mapa.grid(row=1, column=0, columnspan=2, sticky="w", padx=10, pady=(0, 6))
        f2.columnconfigure(0, weight=1)

        f3 = ttk.LabelFrame(self._conteudo, text=" 3) Como enviar ")
        f3.pack(fill="x", **self.pad)
        l1 = ttk.Frame(f3)
        l1.pack(fill="x", padx=6, pady=(4, 0))
        ttk.Radiobutton(l1, text="Mover (tira da pasta de origem)", value="mover", variable=self.var_acao).pack(side="left", padx=6)
        ttk.Radiobutton(l1, text="Copiar (deixa também na origem)", value="copiar", variable=self.var_acao).pack(side="left", padx=14)
        for texto, var, dica in (
                ("Criar a pasta da pessoa se ela ainda não tiver (usa o nome do cadastro)", self.var_criar_pessoa,
                 "Quando o dono do arquivo está no cadastro mas ainda não tem pasta, a pasta é criada no padrão do mapa, com as subpastas do modelo."),
                ("Criar as subpastas que faltarem", self.var_criar_sub, "Se a pasta de destino (ex.: Benefícios) não existir na pasta da pessoa, ela é criada."),
                ("Não enviar se já existir arquivo com o mesmo nome no destino", self.var_bloquear,
                 "Ligado: nome repetido não é enviado (o log avisa). Desligado: igual = pula e diferente entra com “ 02”."),
                ("Enviar também os DUVIDOSOS (só uma palavra do nome bate)", self.var_duvidosos,
                 "Desligado (recomendado): arquivo em que só UMA palavra de um nome bate não é enviado; o log mostra o parecido.")):
            c = ttk.Checkbutton(f3, text=texto, variable=var)
            c.pack(anchor="w", padx=12, pady=1)
            self._tooltip(c, dica)
        l2 = ttk.Frame(f3)
        l2.pack(fill="x", padx=10, pady=(4, 8))
        ttk.Label(l2, text="Acrescentar no começo do nome do arquivo:").pack(side="left")
        e = ttk.Entry(l2, textvariable=self.var_prefixo, width=22)
        e.pack(side="left", padx=6)
        self._tooltip(e, "Opcional. Pode usar {mesano} (102026), {data} (05-11-2026), {ano}, {mes}, {codigo} e {nome}.\n"
                         "Ex.: “{mesano} ” põe 102026 antes do nome. Se o arquivo já começa assim, não repete.")
        ttk.Label(l2, text="(ex.: {mesano} )", style="Suave.TLabel").pack(side="left")

        f = ttk.Frame(self._conteudo)
        f.pack(fill="x", padx=10, pady=8)
        ttk.Button(f, text="🔍 Conferir (não envia nada)", command=self._conferir).pack(side="left")
        self.btn_executar = ttk.Button(f, text="📤 Enviar para as pastas", command=self._enviar)
        self.btn_executar.pack(side="left", padx=10)
        ttk.Button(f, text="➕ Pasta de pessoa nova…", command=self._pessoa_nova).pack(side="left")
        self._criar_area_log(height=14)

    def _escolher_arquivos(self):
        arqs = filedialog.askopenfilenames(filetypes=[("Todos os arquivos", "*.*")])
        if arqs:
            atual = self.var_entrada.get().strip()
            if atual and os.path.isdir(atual):
                if not hasattr(self, "_pasta_anterior"):
                    self._pasta_anterior = {}
                self._pasta_anterior[str(self.var_entrada)] = atual
            self.var_entrada.set("|".join(arqs))

    def obter_config(self) -> dict:
        return {"entrada": self._persistente(self.var_entrada), "destino_id": self._destino_id, "acao": self.var_acao.get(),
                "criar_pessoa": self.var_criar_pessoa.get(), "criar_sub": self.var_criar_sub.get(),
                "bloquear": self.var_bloquear.get(), "prefixo": self.var_prefixo.get()}

    # ── destinos ─────────────────────────────────────────────────────────────
    def _recarregar_destinos(self):
        self._destinos = M.destinos(M.carregar_mapa())
        self.cb_destino.configure(values=[d["rotulo"] for d in self._destinos])
        atual = next((d for d in self._destinos if d["id"] == self._destino_id), None)
        if atual is None and self._destinos:
            atual = self._destinos[-1] if len(self._destinos) == 1 else None
        self.var_destino.set(atual["rotulo"] if atual else "")
        self._destino_id = atual["id"] if atual else ""
        if not self._destinos:
            self.lbl_mapa.config(text="Ainda não há um mapa de pastas. Clique em “🗂 Mapa de pastas…” para dizer onde ficam as pastas "
                                       "(ou use “📂 Importar da rede” lá dentro: o programa descobre sozinho a partir de uma pasta que já existe).",
                                 foreground=PALETA["aviso"])
        else:
            self.lbl_mapa.config(text="Escolha o destino na lista (todo item do mapa é um destino). Ex.: Prontuários › Ativos › 👤 pasta de cada pessoa › Benefícios.",
                                 foreground=PALETA["suave"])

    def _escolheu_destino(self):
        d = next((x for x in self._destinos if x["rotulo"] == self.var_destino.get()), None)
        self._destino_id = d["id"] if d else ""

    def _destino_atual(self):
        return next((d for d in self._destinos if d["id"] == self._destino_id), None)

    # ── botões ───────────────────────────────────────────────────────────────
    def _conferir(self):
        self._so_conferir = True
        self._iniciar_thread()

    def _enviar(self):
        if not messagebox.askyesno("Enviar para as pastas", "Enviar agora os arquivos para as pastas?\n\n"
                                   "Dica: use “Conferir” antes para ver para onde cada um vai. Depois dá para desfazer pelo botão ↩ Desfazer."):
            return
        self._so_conferir = False
        self._iniciar_thread()

    def _pessoa_nova(self):
        """Cria a pasta de uma pessoa nova (com as subpastas do modelo) e, se quiser, já a coloca no cadastro."""
        mapa = M.carregar_mapa()
        opcoes = [(d["rotulo"], d["cadeia"]) for d in M.destinos(mapa) if d["cadeia"][-1]["tipo"] == "pessoa"]
        topo = self.winfo_toplevel()
        if not opcoes:
            messagebox.showinfo("Pasta de pessoa nova", "O mapa ainda não tem uma “pasta de cada pessoa”.\nAbra o 🗂 Mapa de pastas e acrescente uma.", parent=topo)
            return
        win = tk.Toplevel(topo)
        win.title("Pasta de pessoa nova")
        win.transient(topo)
        win.resizable(False, False)
        ttk.Label(win, text="Pasta de pessoa nova", style="Titulo.TLabel").pack(anchor="w", padx=18, pady=(14, 6))
        v_onde, v_nome, v_cod, v_cad = tk.StringVar(value=opcoes[0][0]), tk.StringVar(), tk.StringVar(), tk.BooleanVar(value=True)
        quad = ttk.Frame(win)
        quad.pack(padx=18)
        ttk.Label(quad, text="Onde:").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Combobox(quad, textvariable=v_onde, values=[o[0] for o in opcoes], state="readonly", width=60).grid(row=0, column=1, pady=3)
        ttk.Label(quad, text="Nome da pessoa:").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(quad, textvariable=v_nome, width=40).grid(row=1, column=1, sticky="w", pady=3)
        ttk.Label(quad, text="Código (se houver):").grid(row=2, column=0, sticky="w", pady=3)
        ttk.Entry(quad, textvariable=v_cod, width=24).grid(row=2, column=1, sticky="w", pady=3)
        ttk.Checkbutton(win, text="Cadastrar também na planilha de cadastro", variable=v_cad).pack(anchor="w", padx=18, pady=(6, 0))
        lbl = ttk.Label(win, text="", style="Suave.TLabel", wraplength=esc(520), justify="left")
        lbl.pack(anchor="w", padx=18, pady=(4, 0))

        def previa(*_):
            cad = next((c for t, c in opcoes if t == v_onde.get()), None)
            if cad and v_nome.get().strip():
                i = M.indice_pessoa(cad)
                lbl.config(text="Vai criar:  " + os.path.join(M.pasta_base(cad, i), M.preencher(cad[i].get("padrao") or "{nome}", {"nome": v_nome.get().strip(), "codigo": v_cod.get().strip()})))
        for v in (v_onde, v_nome, v_cod):
            v.trace_add("write", previa)

        def criar():
            nome, cod = v_nome.get().strip(), v_cod.get().strip()
            cad = next((c for t, c in opcoes if t == v_onde.get()), None)
            if not nome or not cad:
                messagebox.showinfo("Pasta de pessoa nova", "Escreva o nome da pessoa.", parent=win)
                return
            i = M.indice_pessoa(cad)
            base = M.pasta_base(cad, i)
            if not os.path.isdir(base):
                messagebox.showerror("Pasta de pessoa nova", f"Não achei a pasta onde ficam as pessoas:\n{base}", parent=win)
                return
            try:
                pasta = M.criar_pasta_da_pessoa(cad, i, {"nome": nome, "codigo": cod})
            except OSError as e:
                messagebox.showerror("Pasta de pessoa nova", f"Não consegui criar:\n{e}", parent=win)
                return
            extra = ""
            plan = self.var_planilha.get().strip()
            if v_cad.get() and plan and os.path.isfile(plan):
                try:
                    caminhos.adicionar_pessoa(plan, cod, nome)
                    extra = "\nPessoa acrescentada ao cadastro."
                except Exception as e:
                    extra = f"\n⚠ Não consegui acrescentar ao cadastro: {e}"
            elif v_cad.get():
                extra = "\n(Cadastro não definido: a pessoa não foi acrescentada à planilha.)"
            win.destroy()
            self._log(f"✓ Pasta criada: {pasta}")
            messagebox.showinfo("Pasta de pessoa nova", f"Pasta criada com as subpastas do modelo:\n{pasta}{extra}", parent=topo)
        rod = ttk.Frame(win)
        rod.pack(fill="x", padx=18, pady=(10, 14))
        ttk.Button(rod, text="Criar pasta", style="Accent.TButton", command=criar).pack(side="right")
        ttk.Button(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=8)
        win.bind("<Escape>", lambda e: win.destroy())
        win.grab_set()

    # ── regras ───────────────────────────────────────────────────────────────
    @staticmethod
    def _arquivo_temporario(caminho):
        nome = os.path.basename(caminho)
        if nome.startswith(("~$", ".")) or nome.lower().endswith((".tmp", ".lnk")) or nome.lower() in ("thumbs.db", "desktop.ini"):
            return True
        try:
            import ctypes
            attr = ctypes.windll.kernel32.GetFileAttributesW(str(caminho))
            return attr != -1 and bool(attr & 0x2)
        except Exception:
            return False

    @staticmethod
    def _prefixo(modelo, pessoa):
        agora = time.localtime()
        return (modelo.replace("{mesano}", time.strftime("%m%Y", agora)).replace("{data}", time.strftime("%d-%m-%Y", agora))
                .replace("{ano}", time.strftime("%Y", agora)).replace("{mes}", time.strftime("%m", agora))
                .replace("{codigo}", (pessoa or {}).get("codigo", "")).replace("{nome}", (pessoa or {}).get("nome", "")))

    def _nome_livre(self, destino, nome, origem):
        """(nome_final, motivo): None = não envia. Nunca sobrescreve."""
        alvo = os.path.join(destino, nome)
        if not os.path.exists(alvo):
            return nome, ""
        if self.var_bloquear.get():
            return None, "⛔ BLOQUEADO: já existe lá um arquivo com esse nome"
        try:
            if os.path.getsize(alvo) == os.path.getsize(origem) and filecmp.cmp(alvo, origem, shallow=False):
                return None, "já existe lá um arquivo igual"
        except OSError:
            pass
        stem, ext = os.path.splitext(nome)
        stem = re.sub(r"\s+\d{2}$", "", stem)
        n = 2
        while os.path.exists(os.path.join(destino, f"{stem} {n:02d}{ext}")):
            n += 1
        return f"{stem} {n:02d}{ext}", f"já havia outro arquivo com esse nome: entra como “ {n:02d}”"

    def _listar_arquivos(self):
        valor = self.var_entrada.get().strip()
        if "|" in valor:
            return [p for p in valor.split("|") if os.path.isfile(p)]
        if os.path.isfile(valor):
            return [valor]
        if os.path.isdir(valor):
            return [os.path.join(valor, f) for f in sorted(os.listdir(valor)) if os.path.isfile(os.path.join(valor, f))]
        return []

    def _processar(self):
        simular, self._so_conferir = self._so_conferir, False
        destino = self._destino_atual()
        if not destino:
            self._log("❌ Escolha para onde enviar (e, se ainda não existe, monte o 🗂 Mapa de pastas).")
            return
        arquivos = self._listar_arquivos()
        if not arquivos:
            self._log("❌ Escolha a pasta (ou os arquivos) a enviar.")
            return
        temporarios = [a for a in arquivos if self._arquivo_temporario(a)]
        if temporarios:
            arquivos = [a for a in arquivos if a not in temporarios]
            self._log(f"ℹ️ Ignorei {len(temporarios)} arquivo(s) temporário(s)/oculto(s) (ex.: “{os.path.basename(temporarios[0])}”).\n")
        cadeia = destino["cadeia"]
        i_p = M.indice_pessoa(cadeia)
        candidatos = []
        if i_p is not None:
            base = M.pasta_base(cadeia, i_p)
            if not os.path.isdir(base):
                self._log(f"❌ Não achei a pasta onde ficam as pessoas: {base}")
                return
            candidatos = M.candidatos_de_pastas(base, cadeia[i_p].get("padrao") or "{nome}")
            plan = self.var_planilha.get().strip()
            if plan and os.path.isfile(plan):
                try:
                    candidatos += M.candidatos_do_cadastro(caminhos.carregar_cadastro(plan), candidatos)
                except Exception as e:
                    self._log(f"⚠ Não consegui ler o cadastro ({e}). Vou usar só as pastas que já existem.\n")
        mover = self.var_acao.get() == "mover"
        rot = destino["rotulo"]
        self._log(("🔍 CONFERÊNCIA (nada será alterado)" if simular else ("📤 Enviando (mover)" if mover else "📤 Enviando (copiar)"))
                  + f" — {len(arquivos)} arquivo(s) → {rot}\n")
        if i_p is not None:
            self._log(f"   {len(candidatos)} pessoa(s) para comparar ({sum(1 for c in candidatos if c['fonte'] == 'pasta')} com pasta"
                      f"{', ' + str(sum(1 for c in candidatos if c['fonte'] == 'cadastro')) + ' só no cadastro' if any(c['fonte'] == 'cadastro' for c in candidatos) else ''}).\n")
        enviados = pulados = problemas = 0
        for arq in arquivos:
            nome = os.path.basename(arq)
            if self._cancelado():
                self._log("⏹ Cancelado.")
                break
            pessoa = None
            aviso = ""
            if i_p is not None:
                cand, nivel, motivo = M.identificar(nome, candidatos)
                if cand is None:
                    problemas += 1
                    self._log(f"❌ {nome}: {motivo}")
                    continue
                if nivel == "duvidoso" and not self.var_duvidosos.get():
                    problemas += 1
                    self._log(f"❌ {nome}: DUVIDOSO — {motivo} ({cand['nome']}). Não enviei: renomeie com o nome completo (ou marque “Enviar também os duvidosos”)")
                    continue
                aviso = motivo if nivel == "duvidoso" else ""
                pessoa = cand.get("pessoa") or {"nome": cand["nome"], "codigo": cand.get("codigo", "")}
                pasta, criar, motivo = M.planejar_destino(cadeia, cand, self.var_criar_pessoa.get(), self.var_criar_sub.get())
            else:
                pasta, criar, motivo = M.planejar_destino(cadeia, {"nome": ""}, False, self.var_criar_sub.get())
            if not pasta:
                problemas += 1
                self._log(f"❌ {nome}: {motivo}")
                continue
            nome_dest = nome
            pref = self._prefixo(self.var_prefixo.get(), pessoa).strip() if self.var_prefixo.get().strip() else ""
            if pref and not nome.lower().startswith(pref.lower()):
                nome_dest = f"{pref} {nome}" if not self.var_prefixo.get().endswith(" ") else f"{pref} {nome}"
            final, motivo2 = self._nome_livre(pasta, nome_dest, arq) if os.path.isdir(pasta) else (nome_dest, "")
            quem = pessoa["nome"] if pessoa else "pasta fixa"
            if final is None:
                pulados += 1
                self._log(f"{'' if motivo2.startswith('⛔') else '⏭ '}{nome_dest}: {motivo2} ({quem})")
                continue
            notas = "".join(f"   ⚠ {x}" for x in (aviso, motivo2) if x)
            extra = f"  (cria: {', '.join(criar)})" if criar else ""
            renomeado = f"  [vira “{final}”]" if final != nome else ""
            rel = os.path.relpath(pasta, cadeia[0].get("caminho") or pasta) if cadeia[0].get("caminho") else pasta
            self.var_pasta_abrir.set(cadeia[0].get("caminho") or "")
            if simular:
                enviados += 1
                self._log(f"✓ {nome}{renomeado}  →  {quem}  ›  {rel}{extra}{notas}")
                continue
            try:
                if i_p is not None and any(x.startswith("pasta de ") for x in criar):
                    M.criar_pasta_da_pessoa(cadeia, i_p, pessoa)          # pasta nova: já com todas as subpastas do modelo
                os.makedirs(pasta, exist_ok=True)
                (shutil.move if mover else shutil.copy2)(arq, os.path.join(pasta, final))
                enviados += 1
                self._log(f"✓ {nome}{renomeado}  →  {quem}  ›  {rel}{extra}{notas}")
            except Exception as e:
                problemas += 1
                self._log(f"❌ {nome}: erro ao enviar ({e})")
        self._log(f"\n✨ {'Conferência' if simular else 'Concluído'}: {enviados} {'iriam' if simular else 'enviado(s)'}"
                  + (f" · {pulados} bloqueado(s)/já existiam" if pulados else "") + (f" · ⚠ {problemas} com problema" if problemas else ""))
