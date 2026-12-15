# -*- coding: utf-8 -*-
"""Janelas do CADASTRO (a planilha de pessoas): escolher o formato (colunas) e criar uma planilha nova.
A leitura e o perfil ficam em cpdf_caminhos.py (perfil_cadastro, carregar_cadastro…)."""
import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import cpdf_caminhos as cam
def esc(px):
    """Tamanho em pixels ajustado ao zoom do Windows (só os programas com tema_central tratam; nos outros fica como está).
    A importação é feita na hora do uso para não criar importação circular com o tema_central."""
    try:
        from tema_central import esc as _esc
        return _esc(px)
    except Exception:
        return int(px)

SEPARADORES = [("Detectar sozinho", ""), ("Ponto e vírgula  ;", ";"), ("Vírgula  ,", ","), ("Tabulação", "\t"), ("Barra vertical  |", "|")]
CODIFICACOES = [("Detectar sozinha", ""), ("UTF-8", "utf-8-sig"), ("Windows (Excel antigo)", "cp1252")]
NENHUMA = "(nenhuma)"
AUTO = "(detectar sozinho)"


def dialogo_cadastro(master, var_planilha, ao_salvar=None):
    """Janela 'Formato do cadastro'. `var_planilha`: StringVar com o caminho da planilha (é atualizada se a pessoa trocar o arquivo)."""
    win = tk.Toplevel(master)
    win.title("Formato do cadastro")
    win.transient(master)
    win.geometry(f"{esc(900)}x{min(esc(780), max(esc(560), win.winfo_screenheight() - 110))}")
    win.minsize(esc(780), esc(540))

    perfil = cam.perfil_cadastro()
    caminho0 = var_planilha.get().strip()
    mesmo = bool(caminho0) and cam._mesmo_arquivo(perfil.get("arquivo", ""), caminho0)
    if not mesmo:                                               # arquivo novo: começa do zero (a detecção sugere as colunas)
        perfil = dict(cam.PERFIL_PADRAO, colunas={})

    v_arq = tk.StringVar(value=caminho0)
    v_cab = tk.IntVar(value=int(perfil.get("cabecalho") or 1))
    v_aba = tk.StringVar(value=perfil.get("aba") or "")
    v_sep = tk.StringVar(value=next((n for n, v in SEPARADORES if v == perfil.get("separador", "")), SEPARADORES[0][0]))
    v_cod = tk.StringVar(value=next((n for n, v in CODIFICACOES if v == perfil.get("codificacao", "")), CODIFICACOES[0][0]))
    v_rot = tk.StringVar(value=perfil.get("rotulo_codigo") or "Código")
    v_saiu = tk.StringVar(value=perfil.get("valor_saiu") or "")
    v_map = {papel: tk.StringVar(value=AUTO) for papel in ("re", "nome", "saida")}
    for papel, var in v_map.items():
        valor = (perfil.get("colunas") or {}).get(papel)
        if valor == cam.SEM_COLUNA:
            var.set(NENHUMA)
        elif valor:
            var.set(valor)
    estado = {"df": None}

    rod = ttk.Frame(win)
    rod.pack(side="bottom", fill="x", padx=16, pady=(6, 12))
    ttk.Label(win, text="Formato do cadastro", style="Titulo.TLabel").pack(anchor="w", padx=18, pady=(14, 0))
    ttk.Label(win, text="O cadastro é a planilha das pessoas (clientes, funcionários…) que o programa consulta para saber o nome e o código de cada uma. "
                        "Ela pode ter as colunas que você quiser: aqui você só aponta quais são o código e o nome.",
              style="Sub.TLabel", wraplength=esc(830), justify="left").pack(anchor="w", padx=18, pady=(0, 8))

    f1 = ttk.LabelFrame(win, text=" 1) A planilha ")
    f1.pack(fill="x", padx=16, pady=4)
    ttk.Entry(f1, textvariable=v_arq).grid(row=0, column=0, sticky="ew", padx=8, pady=6)
    f1.columnconfigure(0, weight=1)

    def procurar():
        c = filedialog.askopenfilename(parent=win, title="Planilha de pessoas",
                                       filetypes=[("Planilhas (Excel / CSV)", "*.xlsx *.xlsm *.xls *.csv *.txt"), ("Todos", "*.*")])
        if c:
            v_arq.set(c)
            ler()
    ttk.Button(f1, text="Procurar…", command=procurar).grid(row=0, column=1, padx=4)
    ttk.Button(f1, text="Criar planilha nova…", command=lambda: criar_novo(win, v_arq, depois=ler)).grid(row=0, column=2, padx=(4, 8))

    f2 = ttk.LabelFrame(win, text=" 2) Como ela está organizada ")
    f2.pack(fill="x", padx=16, pady=4)
    ttk.Label(f2, text="Cabeçalho na linha:").grid(row=0, column=0, sticky="w", padx=(8, 4), pady=6)
    ttk.Spinbox(f2, from_=1, to=50, width=4, textvariable=v_cab, command=lambda: ler()).grid(row=0, column=1, sticky="w")
    ttk.Label(f2, text="   Aba (Excel):").grid(row=0, column=2, sticky="w")
    cb_aba = ttk.Combobox(f2, textvariable=v_aba, width=22, state="readonly", values=[])
    cb_aba.grid(row=0, column=3, sticky="w", padx=4)
    ttk.Label(f2, text="Separador (só CSV):").grid(row=1, column=0, sticky="w", padx=(8, 4), pady=(0, 6))
    cb_sep = ttk.Combobox(f2, textvariable=v_sep, width=18, state="readonly", values=[n for n, _v in SEPARADORES])
    cb_sep.grid(row=1, column=1, sticky="w", pady=(0, 6))
    ttk.Label(f2, text="   Acentos (só CSV):").grid(row=1, column=2, sticky="e", pady=(0, 6))
    cb_cod = ttk.Combobox(f2, textvariable=v_cod, width=24, state="readonly", values=[n for n, _v in CODIFICACOES])
    cb_cod.grid(row=1, column=3, sticky="w", padx=4, pady=(0, 6))
    for cb in (cb_aba, cb_sep, cb_cod):
        cb.bind("<<ComboboxSelected>>", lambda e: ler())

    f3 = ttk.LabelFrame(win, text=" 3) Prévia (primeiras linhas) ")
    f3.pack(fill="both", expand=True, padx=16, pady=4)
    tv = ttk.Treeview(f3, show="headings", height=4)
    sx = ttk.Scrollbar(f3, orient="horizontal", command=tv.xview)
    sy = ttk.Scrollbar(f3, orient="vertical", command=tv.yview)
    tv.configure(xscrollcommand=sx.set, yscrollcommand=sy.set)
    tv.grid(row=0, column=0, sticky="nsew")
    sy.grid(row=0, column=1, sticky="ns")
    sx.grid(row=1, column=0, sticky="ew")
    f3.rowconfigure(0, weight=1)
    f3.columnconfigure(0, weight=1)
    lbl_prev = ttk.Label(f3, text="", style="Suave.TLabel")
    lbl_prev.grid(row=2, column=0, columnspan=2, sticky="w", padx=6, pady=(2, 4))

    f4 = ttk.LabelFrame(win, text=" 4) O que é cada coluna ")
    f4.pack(side="bottom", fill="x", padx=16, pady=4, before=f3)          # em janela baixa quem encolhe é a prévia
    cbs = {}
    linhas = (("re", "Código da pessoa (RE, CPF, nº do processo…):", True),
              ("nome", "Nome da pessoa:", True),
              ("saida", "Situação / saída (opcional):", False))
    for i, (papel, rotulo, obrig) in enumerate(linhas):
        ttk.Label(f4, text=rotulo).grid(row=i, column=0, sticky="w", padx=(8, 4), pady=4)
        cb = ttk.Combobox(f4, textvariable=v_map[papel], width=34, state="readonly", values=[AUTO])
        cb.grid(row=i, column=1, sticky="w", padx=4)
        cb.bind("<<ComboboxSelected>>", lambda e: resumo())
        cbs[papel] = cb
    ttk.Label(f4, text="Conta como “saiu / inativo” quando a situação for:").grid(row=3, column=0, sticky="w", padx=(8, 4), pady=4)
    ttk.Entry(f4, textvariable=v_saiu, width=22).grid(row=3, column=1, sticky="w", padx=4)
    ttk.Label(f4, text="(vazio = qualquer valor preenchido)", style="Suave.TLabel").grid(row=3, column=2, sticky="w", padx=4)
    ttk.Label(f4, text="Nas telas, o código se chama:").grid(row=4, column=0, sticky="w", padx=(8, 4), pady=(4, 8))
    ttk.Entry(f4, textvariable=v_rot, width=22).grid(row=4, column=1, sticky="w", padx=4, pady=(4, 8))
    ttk.Button(f4, text="🔎 Detectar sozinho", command=lambda: detectar()).grid(row=0, column=2, sticky="w", padx=12)
    lbl_res = ttk.Label(win, text="", wraplength=esc(830), justify="left")
    lbl_res.pack(side="bottom", anchor="w", padx=18, pady=(2, 0), before=f4)

    def _perfil_atual():
        p = dict(cam.PERFIL_PADRAO)
        p["arquivo"] = v_arq.get().strip()
        p["cabecalho"] = max(1, int(v_cab.get() or 1))
        p["aba"] = v_aba.get() if v_aba.get() in cb_aba["values"] else ""
        p["separador"] = dict(SEPARADORES).get(v_sep.get(), "")
        p["codificacao"] = dict(CODIFICACOES).get(v_cod.get(), "")
        p["colunas"] = {}
        for papel, var in v_map.items():
            val = var.get()
            if val == NENHUMA:
                p["colunas"][papel] = cam.SEM_COLUNA
            elif val and val != AUTO:
                p["colunas"][papel] = val
        p["rotulo_codigo"] = v_rot.get().strip() or "Código"
        p["valor_saiu"] = v_saiu.get().strip()
        return p

    def ler():
        caminho = v_arq.get().strip()
        tv.delete(*tv.get_children())
        estado["df"] = None
        if not caminho or not os.path.isfile(caminho):
            lbl_prev.config(text="Escolha a planilha.")
            lbl_res.config(text="")
            return
        eh_csv = caminho.lower().endswith((".csv", ".txt"))
        cb_sep.state(["!disabled"] if eh_csv else ["disabled"])
        cb_cod.state(["!disabled"] if eh_csv else ["disabled"])
        abas = [] if eh_csv else cam.abas_do_excel(caminho)
        cb_aba.configure(values=abas, state="readonly" if abas else "disabled")
        if abas and v_aba.get() not in abas:
            v_aba.set(abas[0])
        try:
            df = cam.ler_tabela(caminho, perfil=_perfil_atual())
        except Exception as e:
            lbl_prev.config(text=f"⚠ Não consegui ler: {str(e)[:140]}")
            lbl_res.config(text="")
            return
        estado["df"] = df
        cols = [str(c) for c in df.columns]
        tv.configure(columns=cols)
        for c in cols:
            tv.heading(c, text=c)
            tv.column(c, width=esc(max(80, min(220, len(c) * 9 + 20))), stretch=False)
        for _i, linha in df.head(8).iterrows():
            tv.insert("", "end", values=["" if str(v).lower() in ("nan", "none", "nat") else str(v) for v in linha.tolist()])
        lbl_prev.config(text=f"{len(df)} linha(s), {len(cols)} coluna(s). Se o cabeçalho (nomes das colunas) não aparece acima, ajuste “Cabeçalho na linha”.")
        for papel, cb in cbs.items():
            cb.configure(values=[AUTO] + ([NENHUMA] if papel == "saida" else []) + cols)
            if v_map[papel].get() not in cb["values"]:
                v_map[papel].set(AUTO)
        resumo()

    def detectar():
        df = estado["df"]
        if df is None:
            return
        ach = cam._detectar_colunas(df)
        for papel in ("re", "nome", "saida"):
            v_map[papel].set(str(ach[papel]) if papel in ach else (NENHUMA if papel == "saida" else AUTO))
        resumo()

    def resumo():
        df = estado["df"]
        if df is None:
            return
        try:
            pessoas = cam.carregar_cadastro_de(df, _perfil_atual())
        except Exception as e:
            lbl_res.config(text=f"⚠ {e}", foreground=cam_cor("erro"))
            return
        n_ativos = sum(1 for p in pessoas if p["ativo"])
        ex = pessoas[0] if pessoas else None
        txt = f"✔ {len(pessoas)} pessoa(s) lidas" + (f" ({n_ativos} ativas, {len(pessoas) - n_ativos} inativas)" if len(pessoas) != n_ativos else "")
        if ex:
            txt += f".   Exemplo:  {ex['codigo']}  —  {ex['nome']}"
        lbl_res.config(text=txt, foreground=cam_cor("ok"))

    def salvar():
        caminho = v_arq.get().strip()
        if not caminho or not os.path.isfile(caminho):
            messagebox.showinfo("Cadastro", "Escolha a planilha primeiro.", parent=win)
            return
        p = _perfil_atual()
        try:
            cam.carregar_cadastro_de(estado["df"] if estado["df"] is not None else cam.ler_tabela(caminho, perfil=p), p)
        except Exception as e:
            messagebox.showwarning("Cadastro", f"Ainda não dá para ler as pessoas:\n{e}", parent=win)
            return
        cam.salvar_perfil_cadastro(p)
        var_planilha.set(caminho)
        win.destroy()
        if ao_salvar:
            ao_salvar()

    b = ttk.Button(rod, text="Salvar formato", style="Accent.TButton", command=salvar)
    b.pack(side="right")
    ttk.Button(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=8)
    win.bind("<Escape>", lambda e: win.destroy())
    ler()
    if estado["df"] is not None and not any(v.get() != AUTO for v in v_map.values()):
        detectar()
    win.grab_set()
    return win


def cam_cor(papel):
    try:
        from tema_central import PALETA
        return PALETA[papel]
    except Exception:
        return {"ok": "#15803d", "erro": "#b91c1c"}.get(papel, "#000000")


def criar_novo(master, var_planilha, depois=None):
    """Cria uma planilha de cadastro nova: a pessoa escolhe os nomes das colunas (a 1ª é o código e a 2ª é o nome)."""
    win = tk.Toplevel(master)
    win.title("Criar cadastro novo")
    win.transient(master)
    win.resizable(False, False)
    ttk.Label(win, text="Criar cadastro novo", style="Titulo.TLabel").pack(anchor="w", padx=18, pady=(14, 0))
    ttk.Label(win, text="Escreva os nomes das colunas, separados por vírgula. A 1ª coluna é o CÓDIGO que identifica a pessoa "
                        "(CPF, nº do processo, RE…) e a 2ª é o NOME. As demais são livres.", style="Sub.TLabel",
              wraplength=esc(520), justify="left").pack(anchor="w", padx=18, pady=(0, 8))
    v = tk.StringVar(value="CPF, Nome, Telefone, E-mail")
    ttk.Entry(win, textvariable=v, width=64).pack(padx=18, pady=4)
    ttk.Label(win, text="Exemplos:  CPF, Nome, Telefone   ·   Nº do processo, Cliente, Situação   ·   RE, Nome, Cargo, Admissão",
              style="Suave.TLabel").pack(anchor="w", padx=18)

    def criar():
        colunas = [c.strip() for c in v.get().split(",") if c.strip()]
        if len(colunas) < 2:
            messagebox.showinfo("Cadastro", "Informe pelo menos duas colunas (código e nome).", parent=win)
            return
        caminho = filedialog.asksaveasfilename(parent=win, title="Onde salvar o cadastro", defaultextension=".xlsx",
                                               initialfile="cadastro.xlsx", filetypes=[("Excel", "*.xlsx")])
        if not caminho:
            return
        if os.path.exists(caminho) and not messagebox.askyesno("Cadastro", "Esse arquivo já existe e seria substituído. Continuar?", parent=win):
            return
        try:
            cam.criar_cadastro_vazio(caminho, colunas, 0, 1)
        except Exception as e:
            messagebox.showerror("Cadastro", f"Não foi possível criar:\n{e}", parent=win)
            return
        var_planilha.set(caminho)
        win.destroy()
        messagebox.showinfo("Cadastro", f"Cadastro criado com as colunas: {', '.join(colunas)}.\n"
                            "Preencha no Excel, ou cadastre pessoas pelo botão “Pasta de pessoa nova” em Enviar para as pastas.",
                            parent=master)
        if depois:
            depois()
    rod = ttk.Frame(win)
    rod.pack(fill="x", padx=18, pady=(10, 14))
    ttk.Button(rod, text="Escolher onde salvar e criar", style="Accent.TButton", command=criar).pack(side="right")
    ttk.Button(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=8)
    win.bind("<Escape>", lambda e: win.destroy())
    win.grab_set()
    return win
