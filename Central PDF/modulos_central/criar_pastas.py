# -*- coding: utf-8 -*-
"""CRIAR PASTAS: cria a pasta de uma pessoa (ou de qualquer coisa) já com as subpastas de uma REGRA que você mesmo edita.

Uma regra diz: onde criar (pasta raiz), como se chama a pasta ({nome}, {codigo} - {nome}…), se o nome vai em MAIÚSCULAS,
quais subpastas ela tem (uma por linha; "PJ/NF {ano}" cria uma subpasta dentro de outra) e se a pessoa também entra no cadastro.
As regras ficam salvas no CONFIGURACAO.json do programa. Já vêm duas prontas: Colaborador (prontuário CLT) e PJ.
"""
import copy
import os
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import cpdf_caminhos as caminhos
import mapa_pastas as M
from modulos_central.nucleo import AbaBase
from tema_central import esc, PALETA

# Regras que já vêm prontas (a pessoa edita, duplica ou apaga à vontade).
REGRAS_PADRAO = [
    {"nome": "Colaborador (prontuário CLT)",
     "raiz": "",                                  # cada pessoa define a sua pasta raiz em “✎ Editar regra”
     "padrao": "{nome}", "maiusculas": True, "cadastrar": True,
     "subpastas": ["BENEFICIOS", "CONTRATO DE TRABALHO", "DOCUMENTOS PESSOAIS", "ESPELHO DE PONTO", "FERIAS",
                   "FORMAÇÃO E TREINAMENTOS", "OUTROS", "RESCISÃO"]},
    {"nome": "PJ (pasta do administrador)",
     "raiz": "",
     "padrao": "{nome}", "maiusculas": True, "cadastrar": False,
     "subpastas": ["PJ", "PJ/NF {ano}", "PJ/AMIL", "PJ/REEMBOLSOS", "CLT"]},
]

DICA_SUBPASTAS = ("Uma subpasta por linha. Use / para criar uma subpasta dentro de outra (ex.: PJ/NF {ano}).\n"
                  "Dá para usar {ano} (2026), {mes} (11) e {mesano} (112026): entram com a data de hoje.")


def _limpa(r: dict) -> dict:
    """Garante todos os campos de uma regra (configurações antigas ou editadas à mão)."""
    sub = r.get("subpastas", [])
    if isinstance(sub, str):
        sub = sub.splitlines()
    return {"nome": str(r.get("nome", "")).strip() or "Regra sem nome",
            "raiz": str(r.get("raiz", "")).strip(),
            "padrao": str(r.get("padrao", "") or "{nome}"),
            "maiusculas": bool(r.get("maiusculas", False)),
            "cadastrar": bool(r.get("cadastrar", False)),
            "subpastas": [s.strip() for s in sub if str(s).strip()]}


def _datas() -> dict:
    t = time.localtime()
    return {"ano": time.strftime("%Y", t), "mes": time.strftime("%m", t), "mesano": time.strftime("%m%Y", t)}


def preencher_subpasta(texto: str) -> list:
    """'PJ/NF {ano}' → ['PJ', 'NF 2026'] (cada parte com nome válido para o Windows)."""
    d = _datas()
    partes = []
    for p in str(texto).replace("\\", "/").split("/"):
        for k, v in d.items():
            p = p.replace("{" + k + "}", v)
        p = M.nome_seguro(p)
        if p:
            partes.append(p)
    return partes


class AbaCriarPastas(AbaBase):
    """Cria a pasta de uma pessoa com as subpastas da regra escolhida e, se quiser, cadastra a pessoa na planilha."""

    def __init__(self, parent, config, var_planilha_global=None):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        self.var_planilha = var_planilha_global if var_planilha_global is not None else tk.StringVar(value="")
        regras = config.get("regras")
        self.regras = [_limpa(r) for r in regras if isinstance(r, dict)] if isinstance(regras, list) and regras \
            else copy.deepcopy(REGRAS_PADRAO)
        atual = config.get("regra", "")
        self.var_regra = tk.StringVar(value=atual if atual in [r["nome"] for r in self.regras] else self.regras[0]["nome"])
        self.var_nome = tk.StringVar()
        self.var_codigo = tk.StringVar()
        self.var_cargo = tk.StringVar()
        self.var_adm = tk.StringVar()
        self.var_cadastrar = tk.BooleanVar(value=False)
        self.var_subpastas = tk.BooleanVar(value=True)
        self.var_pasta_abrir = tk.StringVar(value="")
        self._job = None
        self._criar_layout()
        self._escolheu_regra()

    # ── interface ────────────────────────────────────────────────────────────
    def _criar_layout(self):
        f1 = ttk.LabelFrame(self._conteudo, text=" 1) Regra ")
        f1.pack(fill="x", **self.pad)
        self.cb_regra = ttk.Combobox(f1, textvariable=self.var_regra, state="readonly", width=44)
        self.cb_regra.grid(row=0, column=0, sticky="w", **self.pad)
        self.cb_regra.bind("<<ComboboxSelected>>", lambda e: self._escolheu_regra())
        for col, (txt, cmd, dica) in enumerate((
                ("✎ Editar regra…", self._editar_regra, "Muda a pasta raiz, o nome da pasta e as subpastas desta regra."),
                ("＋ Nova regra…", self._nova_regra, "Cria uma regra do zero."),
                ("⧉ Duplicar", self._duplicar_regra, "Copia esta regra para você mudar só o que for diferente."),
                ("🗑 Excluir", self._excluir_regra, "Apaga esta regra (as pastas já criadas não são mexidas)."),
                ("✨ Regra com IA…", self._regra_com_ia, "Descreva em português as subpastas que você quer e a IA local (opcional) monta a regra para você conferir."))):
            b = ttk.Button(f1, text=txt, command=cmd)
            b.grid(row=0, column=col + 1, padx=(0, 4), pady=5)
            self._tooltip(b, dica)
        self.lbl_regra = ttk.Label(f1, text="", style="Suave.TLabel", wraplength=esc(900), justify="left")
        self.lbl_regra.grid(row=1, column=0, columnspan=6, sticky="w", padx=10, pady=(0, 6))

        f2 = ttk.LabelFrame(self._conteudo, text=" 2) Dados ")
        f2.pack(fill="x", **self.pad)
        ttk.Label(f2, text="Nome:").grid(row=0, column=0, sticky="w", **self.pad)
        e_nome = ttk.Entry(f2, textvariable=self.var_nome, width=48)
        e_nome.grid(row=0, column=1, columnspan=3, sticky="ew", **self.pad)
        self.lbl_codigo = ttk.Label(f2, text="Código:")
        self.lbl_codigo.grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Entry(f2, textvariable=self.var_codigo, width=18).grid(row=1, column=1, sticky="w", **self.pad)
        ttk.Label(f2, text="Cargo:").grid(row=1, column=2, sticky="e", **self.pad)
        ttk.Entry(f2, textvariable=self.var_cargo, width=30).grid(row=1, column=3, sticky="ew", **self.pad)
        ttk.Label(f2, text="Admissão:").grid(row=2, column=0, sticky="w", **self.pad)
        e_adm = ttk.Entry(f2, textvariable=self.var_adm, width=18)
        e_adm.grid(row=2, column=1, sticky="w", **self.pad)
        self._tooltip(e_adm, "Formato livre — ex.: 28/07/2026. Só vai para o cadastro (se a planilha tiver coluna de admissão).")
        f2.columnconfigure(3, weight=1)
        self.chk_cad = ttk.Checkbutton(self._conteudo, text="Cadastrar também na planilha de cadastro (código, nome, cargo e admissão)",
                                       variable=self.var_cadastrar)
        self.chk_cad.pack(anchor="w", padx=14)
        ttk.Checkbutton(self._conteudo, text="Criar as subpastas da regra", variable=self.var_subpastas).pack(anchor="w", padx=14)
        self.lbl_prev = ttk.Label(self._conteudo, text="", style="Suave.TLabel", wraplength=esc(900), justify="left")
        self.lbl_prev.pack(anchor="w", padx=16, pady=(4, 2))
        for v in (self.var_nome, self.var_codigo):
            v.trace_add("write", lambda *_: self._previa())

        f = ttk.Frame(self._conteudo)
        f.pack(fill="x", padx=10, pady=8)
        self.btn_executar = ttk.Button(f, text="📁 Criar pasta", command=lambda: self._executar(False))
        self.btn_executar.pack(side="left")
        ttk.Button(f, text="🔍 Conferir (não cria nada)", command=lambda: self._executar(True)).pack(side="left", padx=10)
        self._criar_area_log(height=12, expand=True)
        self._rotulo_codigo()

    def _rotulo_codigo(self):
        try:
            self.lbl_codigo.config(text=f"{caminhos.rotulo_codigo()}:")
        except Exception:
            pass

    def obter_config(self) -> dict:
        return {"regras": copy.deepcopy(self.regras), "regra": self.var_regra.get()}

    # ── regras ───────────────────────────────────────────────────────────────
    def _regra_atual(self) -> dict:
        return next((r for r in self.regras if r["nome"] == self.var_regra.get()), self.regras[0])

    def _recarregar_combo(self, escolher=None):
        nomes = [r["nome"] for r in self.regras]
        self.cb_regra.configure(values=nomes)
        self.var_regra.set(escolher if escolher in nomes else nomes[0])
        self._escolheu_regra()

    def _escolheu_regra(self):
        r = self._regra_atual()
        self.var_cadastrar.set(bool(r["cadastrar"]))
        self.cb_regra.configure(values=[x["nome"] for x in self.regras])
        sub = f"{len(r['subpastas'])} subpasta(s)" if r["subpastas"] else "sem subpastas"
        self.lbl_regra.config(text=f"Cria em:  {r['raiz'] or '(defina a pasta raiz em ✎ Editar regra)'}   ·   pasta: {r['padrao']}"
                                   f"{'  (MAIÚSCULAS)' if r['maiusculas'] else ''}   ·   {sub}: " + ", ".join(r["subpastas"][:6])
                                   + (" …" if len(r["subpastas"]) > 6 else ""))
        self.var_pasta_abrir.set(r["raiz"])
        self._rotulo_codigo()
        self._previa()

    def _pessoa(self, r=None) -> dict:
        r = r or self._regra_atual()
        nome = self.var_nome.get().strip()
        return {"nome": nome.upper() if r["maiusculas"] else nome, "codigo": self.var_codigo.get().strip(),
                "cargo": self.var_cargo.get().strip(), "admissao": self.var_adm.get().strip()}

    def _pasta_da_pessoa(self, r: dict, pessoa: dict) -> str:
        existente = M.achar_pasta_da_pessoa(r["raiz"], r["padrao"], pessoa) if r["raiz"] else ""
        return existente or os.path.join(r["raiz"], M.preencher(r["padrao"], pessoa))

    def _previa(self):
        r = self._regra_atual()
        p = self._pessoa(r)
        if not p["nome"]:
            self.lbl_prev.config(text="")
            return
        pasta = self._pasta_da_pessoa(r, p) if r["raiz"] else M.preencher(r["padrao"], p)
        self.lbl_prev.config(text="Vai criar:  " + pasta)

    def _nova_regra(self):
        self._dialogo_regra(None)

    def _editar_regra(self):
        self._dialogo_regra(self._regra_atual())

    def _regra_com_ia(self):
        """Assistente de IA local: descreve as subpastas, a IA monta a lista, a pessoa confere e depois define onde criar."""
        from modulos_central import ia_ui

        def pronto(d):
            nome, n = d["nome"], 2
            while nome in [x["nome"] for x in self.regras]:
                nome, n = f"{d['nome']} {n}", n + 1
            r = _limpa({"nome": nome, "raiz": "", "padrao": "{nome}", "maiusculas": d["maiusculas"], "cadastrar": False,
                        "subpastas": d["subpastas"]})
            self.regras.append(r)
            self._recarregar_combo(nome)
            self.after(250, lambda: self._dialogo_regra(r))           # abre a edição para escolher onde criar as pastas
        ia_ui.assistente_regra(self.winfo_toplevel(), pronto)

    def _duplicar_regra(self):
        r = copy.deepcopy(self._regra_atual())
        base, n = r["nome"] + " (cópia)", 2
        nome = base
        while nome in [x["nome"] for x in self.regras]:
            nome, n = f"{base} {n}", n + 1
        r["nome"] = nome
        self.regras.append(r)
        self._recarregar_combo(nome)
        self._dialogo_regra(r)

    def _excluir_regra(self):
        if len(self.regras) <= 1:
            messagebox.showinfo("Criar pastas", "Precisa sobrar pelo menos uma regra. Edite esta ou crie outra antes.", parent=self.winfo_toplevel())
            return
        r = self._regra_atual()
        if messagebox.askyesno("Criar pastas", f"Excluir a regra “{r['nome']}”?\n(As pastas já criadas por ela não são mexidas.)", parent=self.winfo_toplevel()):
            self.regras.remove(r)
            self._recarregar_combo()

    def _dialogo_regra(self, regra):
        """Janela para editar (ou criar) uma regra."""
        novo = regra is None
        r = _limpa(regra) if regra else _limpa({"nome": "", "raiz": "", "padrao": "{nome}", "maiusculas": False, "cadastrar": False, "subpastas": []})
        topo = self.winfo_toplevel()
        win = tk.Toplevel(topo)
        win.title("Nova regra" if novo else "Editar regra")
        win.transient(topo)
        win.geometry(f"{esc(720)}x{esc(560)}")
        ttk.Label(win, text="Nova regra de pastas" if novo else "Editar regra", style="Titulo.TLabel").pack(anchor="w", padx=18, pady=(14, 6))
        quad = ttk.Frame(win)
        quad.pack(fill="x", padx=18)
        v_nome, v_raiz, v_pad = tk.StringVar(value=r["nome"]), tk.StringVar(value=r["raiz"]), tk.StringVar(value=r["padrao"])
        v_mai, v_cad = tk.BooleanVar(value=r["maiusculas"]), tk.BooleanVar(value=r["cadastrar"])
        ttk.Label(quad, text="Nome da regra:").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(quad, textvariable=v_nome, width=50).grid(row=0, column=1, columnspan=2, sticky="ew", pady=3)
        ttk.Label(quad, text="Criar dentro de:").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(quad, textvariable=v_raiz).grid(row=1, column=1, sticky="ew", pady=3)
        ttk.Button(quad, text="…", width=3, command=lambda: v_raiz.set(filedialog.askdirectory(parent=win) or v_raiz.get())).grid(row=1, column=2, padx=(4, 0))
        ttk.Label(quad, text="Nome da pasta:").grid(row=2, column=0, sticky="w", pady=3)
        ttk.Combobox(quad, textvariable=v_pad, values=M.PADROES_PRONTOS, width=30).grid(row=2, column=1, sticky="w", pady=3)
        ttk.Label(quad, text="Campos: {nome} {codigo} {cargo} {admissao}", style="Suave.TLabel").grid(row=3, column=1, sticky="w")
        quad.columnconfigure(1, weight=1)
        ttk.Checkbutton(win, text="Escrever o nome em MAIÚSCULAS", variable=v_mai).pack(anchor="w", padx=18, pady=(8, 0))
        ttk.Checkbutton(win, text="Cadastrar a pessoa na planilha de cadastro por padrão", variable=v_cad).pack(anchor="w", padx=18)
        ttk.Label(win, text="Subpastas (uma por linha):", font=(None, 9, "bold")).pack(anchor="w", padx=18, pady=(10, 0))
        ttk.Label(win, text=DICA_SUBPASTAS, style="Suave.TLabel", justify="left").pack(anchor="w", padx=18)
        caixa = ttk.Frame(win)
        caixa.pack(fill="both", expand=True, padx=18, pady=6)
        txt = tk.Text(caixa, height=10, font=("Consolas", 10), undo=True, wrap="none")
        sb = ttk.Scrollbar(caixa, command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        txt.pack(side="left", fill="both", expand=True)
        txt.insert("1.0", "\n".join(r["subpastas"]))

        def salvar():
            nome = v_nome.get().strip()
            if not nome:
                messagebox.showinfo("Regra", "Dê um nome para a regra.", parent=win)
                return
            if nome != (regra or {}).get("nome") and nome in [x["nome"] for x in self.regras]:
                messagebox.showinfo("Regra", "Já existe uma regra com esse nome.", parent=win)
                return
            erro = M.padrao_valido(v_pad.get().strip())
            if erro:
                messagebox.showinfo("Regra", erro, parent=win)
                return
            nova = _limpa({"nome": nome, "raiz": v_raiz.get().strip(), "padrao": v_pad.get().strip(), "maiusculas": v_mai.get(),
                           "cadastrar": v_cad.get(), "subpastas": txt.get("1.0", "end").splitlines()})
            if novo:
                self.regras.append(nova)
            else:
                self.regras[self.regras.index(regra)] = nova
            win.destroy()
            self._recarregar_combo(nova["nome"])
        rod = ttk.Frame(win)
        rod.pack(fill="x", padx=18, pady=(4, 14))
        ttk.Button(rod, text="✔ Salvar regra", style="Accent.TButton", command=salvar).pack(side="right")
        ttk.Button(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=8)
        win.bind("<Escape>", lambda e: win.destroy())
        win.grab_set()

    # ── executar ─────────────────────────────────────────────────────────────
    def _executar(self, so_conferir: bool):
        r = copy.deepcopy(self._regra_atual())
        pessoa = self._pessoa(r)
        if not pessoa["nome"]:
            messagebox.showinfo("Criar pastas", "Escreva o nome.", parent=self.winfo_toplevel())
            return
        if not r["raiz"] or not os.path.isdir(r["raiz"]):
            messagebox.showerror("Criar pastas", f"Não achei a pasta onde criar:\n{r['raiz'] or '(vazia)'}\n\nCorrija em “✎ Editar regra”.",
                                 parent=self.winfo_toplevel())
            return
        self._job = {"regra": r, "pessoa": pessoa, "subpastas": self.var_subpastas.get(), "cadastrar": self.var_cadastrar.get(),
                     "plan": self.var_planilha.get().strip(), "so_conferir": so_conferir}
        self._iniciar_thread()

    def _processar(self):
        j = self._job
        r, pessoa, so = j["regra"], j["pessoa"], j["so_conferir"]
        marca = "🔍 [CONFERINDO] " if so else ""
        pasta = self._pasta_da_pessoa(r, pessoa)
        existia = os.path.isdir(pasta)
        if existia:
            self._log(f"{marca}⚠ A pasta já existia — só confiro as subpastas: {pasta}")
        else:
            self._log(f"{marca}📁 Pasta {'seria criada' if so else 'criada'}: {pasta}")
            if not so:
                os.makedirs(pasta, exist_ok=True)
        if j["subpastas"]:
            for sub in r["subpastas"]:
                atual = pasta
                for parte in preencher_subpasta(sub):
                    achada = M.achar_subpasta(atual, parte) if os.path.isdir(atual) else ""
                    atual = achada or os.path.join(atual, parte)
                rel = os.path.relpath(atual, pasta) if atual != pasta else sub
                if os.path.isdir(atual):
                    self._log(f"   · {rel}  (já existe)")
                else:
                    if not so:
                        os.makedirs(atual, exist_ok=True)
                    self._log(f"   ✓ {rel}")
        if j["cadastrar"]:
            self._cadastrar(j["plan"], pessoa, so)
        if not so:
            self.var_pasta_abrir.set(pasta)
            self._log("\n✨ Pasta pronta." if not existia else "\n✨ Subpastas conferidas.")
            try:
                self.after(0, lambda: [v.set("") for v in (self.var_nome, self.var_codigo, self.var_cargo, self.var_adm)])
            except Exception:
                pass
        else:
            self._log("\nℹ Nada foi criado (só conferência).")

    def _cadastrar(self, plan: str, pessoa: dict, so: bool):
        marca = "🔍 [CONFERINDO] " if so else ""
        if not plan or not os.path.isfile(plan):
            self._log("⚠ Cadastro não definido (ou arquivo não encontrado): a pessoa NÃO foi acrescentada à planilha. "
                      "Defina o cadastro lá em cima na tela.")
            return
        try:
            existentes = caminhos.carregar_cadastro(plan)
            cod, nome = pessoa["codigo"], M.chave(pessoa["nome"])
            if (cod and any(M.chave(p["codigo"]) == M.chave(cod) for p in existentes)) or any(M.chave(p["nome"]) == nome for p in existentes):
                self._log(f"ℹ {marca}Já consta no cadastro (mesmo código ou nome) — não acrescentei linha repetida.")
                return
            if so:
                self._log(f"{marca}📊 Seria acrescentada ao cadastro: {cod or '(sem código)'} · {pessoa['nome']}")
                return
            p = caminhos._perfil_do(plan)
            df = caminhos.ler_tabela(plan, perfil=p)
            c = caminhos.colunas_base(df, perfil=p)
            extras = {}
            for papel, valor in (("cargo", pessoa["cargo"]), ("admissao", pessoa["admissao"])):
                if papel in c and valor:
                    extras[str(c[papel])] = valor
            caminhos.adicionar_pessoa(plan, cod, pessoa["nome"], extras)
            self._log(f"✔ Acrescentada ao cadastro: {cod or '(sem código)'} · {pessoa['nome']}")
        except Exception as e:
            self._log(f"⚠ Não consegui acrescentar ao cadastro: {e}")
