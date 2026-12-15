# -*- coding: utf-8 -*-
"""Telas da IA local OPCIONAL: instalar / testar, e o assistente que monta regras de pastas e mapas de pastas a partir de uma descrição."""
import os
import threading
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from modulos_central import ia_local as IA
from tema_central import esc


def _centro(win, master):
    win.update_idletasks()
    try:
        x = master.winfo_rootx() + max(0, (master.winfo_width() - win.winfo_reqwidth()) // 2)
        y = master.winfo_rooty() + max(0, (master.winfo_height() - win.winfo_reqheight()) // 3)
        win.geometry(f"+{x}+{y}")
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════════════════════
#  Instalar / gerenciar a IA
# ══════════════════════════════════════════════════════════════════════════════
def dialogo_instalar(master, ao_concluir=None):
    """Explica o que será baixado e instala (com progresso, cancelar e retomar). `ao_concluir()` roda quando a IA ficar pronta."""
    win = tk.Toplevel(master)
    win.title("IA local (opcional)")
    win.transient(master)
    win.geometry(f"{esc(640)}x{esc(520)}")
    ttk.Label(win, text="🤖  IA local (opcional)", style="Titulo.TLabel").pack(anchor="w", padx=18, pady=(14, 2))
    corpo = ttk.Frame(win)
    corpo.pack(fill="both", expand=True, padx=18)
    lbl_estado = ttk.Label(corpo, text="", wraplength=esc(590), justify="left")
    lbl_estado.pack(anchor="w", pady=(4, 6))
    lbl_info = ttk.Label(corpo, style="Suave.TLabel", wraplength=esc(590), justify="left", text=(
        "A IA ajuda a MONTAR configurações (regras de subpastas e mapas de pastas) a partir de uma descrição em português, e dá uma segunda "
        "opinião sobre o tipo de um documento. Você sempre confere o resultado antes de usar.\n\n"
        f"O que será baixado, uma só vez:\n  • {IA.DESCRICAO[0]}\n  • tamanho: {IA.DESCRICAO[1]}  ·  {IA.DESCRICAO[2]}\n\n"
        "Depois de instalada, funciona SEM internet e nenhum documento sai do computador. O programa de IA (llama-server.exe) não tem "
        "assinatura digital: se o antivírus reclamar, é preciso liberar a pasta da IA. Os dois arquivos têm o SHA-256 conferido.\n\n"
        f"Pasta: {IA.pasta_padrao()}"))
    lbl_info.pack(anchor="w")
    barra = ttk.Progressbar(corpo, maximum=100)
    lbl_prog = ttk.Label(corpo, text="", style="Suave.TLabel", wraplength=esc(590))
    est = {"cancelar": False, "rodando": False}

    def atualizar_estado():
        a = IA.localizar()
        if a:
            lbl_estado.config(text=f"✔ IA instalada.\n   Programa: {a['exe']}\n   Modelo: {a['modelo']}", foreground="#15803d")
        else:
            lbl_estado.config(text="A IA ainda não está instalada.", foreground="#b45309")
    atualizar_estado()

    def progresso(fr, txt=""):
        def _f():
            barra["value"] = fr * 100
            lbl_prog.config(text=txt)
        win.after(0, _f)

    def instalar():
        if est["rodando"]:
            return
        est.update(cancelar=False, rodando=True)
        btn_inst.config(state="disabled")
        barra.pack(fill="x", pady=(8, 2))
        lbl_prog.pack(anchor="w")

        def trabalho():
            erro = None
            try:
                IA.instalar(progresso, lambda: est["cancelar"])
            except IA.Cancelado:
                erro = "Download cancelado. Quando quiser, clique em Instalar de novo: ele continua de onde parou."
            except Exception as e:
                erro = str(e)

            def fim():
                est["rodando"] = False
                if not win.winfo_exists():
                    return
                btn_inst.config(state="normal")
                atualizar_estado()
                if erro:
                    lbl_prog.config(text="⚠ " + erro)
                elif ao_concluir:
                    win.destroy()
                    ao_concluir()
            try:
                win.after(0, fim)
            except Exception:
                pass
        threading.Thread(target=trabalho, daemon=True).start()

    def ja_tenho():
        p = filedialog.askdirectory(parent=win, title="Pasta com o llama-server.exe e o modelo (.gguf)")
        if not p:
            return
        try:
            IA.usar_pasta_existente(p)
        except Exception as e:
            messagebox.showwarning("IA local", str(e), parent=win)
            return
        atualizar_estado()
        if ao_concluir and IA.instalada():
            win.destroy()
            ao_concluir()

    def testar():
        lbl_prog.pack(anchor="w")
        lbl_prog.config(text="Testando… (a 1ª vez carrega o modelo e pode levar alguns segundos)")
        t0 = time.time()

        def trabalho():
            try:
                r = IA.regra_de_pastas("Pasta de cliente com procuração, contrato, petições e provas")
                msg = f"✔ Funcionou em {time.time() - t0:.0f}s. Exemplo de resposta: " + ", ".join(r["pastas"][:6])
            except Exception as e:
                msg = "⚠ " + str(e)
            try:
                win.after(0, lambda: lbl_prog.config(text=msg))
            except Exception:
                pass
        threading.Thread(target=trabalho, daemon=True).start()

    def remover():
        if not messagebox.askyesno("IA local", "Apagar a IA instalada pelo programa (libera ~1,2 GB)?\nVocê pode instalar de novo quando quiser.", parent=win):
            return
        try:
            IA.remover()
        except Exception as e:
            messagebox.showwarning("IA local", str(e), parent=win)
        atualizar_estado()

    rod = ttk.Frame(win)
    rod.pack(fill="x", padx=18, pady=12)
    btn_inst = ttk.Button(rod, text="⬇ Baixar e instalar", style="Accent.TButton", command=instalar)
    btn_inst.pack(side="left")
    ttk.Button(rod, text="Já tenho os arquivos…", command=ja_tenho).pack(side="left", padx=6)
    ttk.Button(rod, text="Testar", command=testar).pack(side="left")
    ttk.Button(rod, text="Remover", command=remover).pack(side="left", padx=6)

    def fechar():
        if est["rodando"]:
            if not messagebox.askyesno("IA local", "O download está em andamento. Cancelar e fechar?\n(Ele continua de onde parou na próxima vez.)", parent=win):
                return
            est["cancelar"] = True
        win.destroy()
    ttk.Button(rod, text="Fechar", command=fechar).pack(side="right")
    win.protocol("WM_DELETE_WINDOW", fechar)
    _centro(win, master)
    win.grab_set()
    return win


# ══════════════════════════════════════════════════════════════════════════════
#  Busca por significado: escolher / instalar o modelo
# ══════════════════════════════════════════════════════════════════════════════
def dialogo_semantica(master, var_modelo, ao_concluir=None):
    """Escolhe, baixa e instala o modelo da busca por significado. `var_modelo` (StringVar) guarda o modelo escolhido;
    `ao_concluir()` roda quando a pessoa confirma um modelo já instalado (ou termina de instalá-lo)."""
    from modulos_central import busca_semantica as S
    win = tk.Toplevel(master)
    win.title("Busca por significado")
    win.transient(master)
    win.geometry(f"{esc(660)}x{esc(560)}")
    ttk.Label(win, text="🧠  Busca por significado", style="Titulo.TLabel").pack(anchor="w", padx=18, pady=(14, 2))
    corpo = ttk.Frame(win)
    corpo.pack(fill="both", expand=True, padx=18)
    ttk.Label(corpo, style="Suave.TLabel", wraplength=esc(610), justify="left", text=(
        "Em vez de procurar a palavra escrita igual, você descreve o assunto (“contrato de aluguel com multa por rescisão”) e o programa acha as "
        "páginas que TRATAM disso, mesmo escritas de outro jeito (“locação”, “quebra do contrato”, “indenização”).\n\n"
        "Para isso ele usa um modelo pequeno que roda só no seu computador, sem internet e sem enviar nenhum documento para fora. É baixado uma "
        "vez, com o SHA-256 conferido. Depois, “Atualizar o índice” também prepara o significado das páginas (só o que mudou).")).pack(anchor="w")
    lf = ttk.LabelFrame(corpo, text=" Modelo ")
    lf.pack(fill="x", pady=(10, 4))
    for mid, m in S.MODELOS.items():
        ttk.Radiobutton(lf, text=m["nome"], value=mid, variable=var_modelo, command=lambda: atualizar()).pack(anchor="w", padx=10, pady=(6, 0))
        ttk.Label(lf, text=m["resumo"], style="Suave.TLabel", wraplength=esc(560), justify="left").pack(anchor="w", padx=(34, 10), pady=(0, 2))
    lbl_estado = ttk.Label(corpo, text="", wraplength=esc(610), justify="left")
    lbl_estado.pack(anchor="w", pady=(6, 2))
    ttk.Label(corpo, style="Suave.TLabel", wraplength=esc(610), justify="left", text=(
        "Trocar de modelo refaz o preparo das páginas (o modelo anterior continua instalado). O programa de IA (llama-server.exe) não tem "
        "assinatura digital: se o antivírus reclamar, libere a pasta da IA.\n"
        f"Pasta: {S.pasta_modelos()}")).pack(anchor="w", pady=(0, 4))
    barra = ttk.Progressbar(corpo, maximum=100)
    lbl_prog = ttk.Label(corpo, text="", style="Suave.TLabel", wraplength=esc(610))
    est = {"cancelar": False, "rodando": False}

    def atualizar():
        mid = var_modelo.get()
        if mid not in S.MODELOS:
            mid = S.MODELO_PADRAO
            var_modelo.set(mid)
        m = S.MODELOS[mid]
        if S.pronto(mid):
            lbl_estado.config(text=f"✔ Instalado: {m['nome']}", foreground="#15803d")
            btn_acao.config(text="✔ Usar este modelo")
            btn_rem.config(state="normal")
        else:
            lbl_estado.config(text=f"Ainda não instalado ({m['resumo'].split(' · ')[0]} a baixar).", foreground="#b45309")
            btn_acao.config(text="⬇ Baixar e instalar")
            btn_rem.config(state="disabled")

    def progresso(fr, txt=""):
        def _f():
            barra["value"] = fr * 100
            lbl_prog.config(text=txt)
        try:
            win.after(0, _f)
        except Exception:
            pass

    def acao():
        mid = var_modelo.get()
        if S.pronto(mid):
            win.destroy()
            if ao_concluir:
                ao_concluir()
            return
        if est["rodando"]:
            return
        est.update(cancelar=False, rodando=True)
        btn_acao.config(state="disabled")
        barra.pack(fill="x", pady=(8, 2))
        lbl_prog.pack(anchor="w")

        def trabalho():
            erro = None
            try:
                S.instalar_modelo(mid, progresso, lambda: est["cancelar"])
            except IA.Cancelado:
                erro = "Download cancelado. Quando quiser, clique em Baixar de novo: ele continua de onde parou."
            except Exception as e:
                erro = str(e)

            def fim():
                est["rodando"] = False
                if not win.winfo_exists():
                    return
                btn_acao.config(state="normal")
                atualizar()
                if erro:
                    lbl_prog.config(text="⚠ " + erro)
                else:
                    win.destroy()
                    if ao_concluir:
                        ao_concluir()
            try:
                win.after(0, fim)
            except Exception:
                pass
        threading.Thread(target=trabalho, daemon=True).start()

    def remover():
        mid = var_modelo.get()
        if not messagebox.askyesno("Busca por significado", f"Apagar o modelo “{S.MODELOS[mid]['nome']}” do computador?\n"
                                   "Você pode baixar de novo quando quiser.", parent=win):
            return
        try:
            S.remover_modelo(mid)
        except Exception as e:
            messagebox.showwarning("Busca por significado", str(e), parent=win)
        atualizar()

    rod = ttk.Frame(win)
    rod.pack(fill="x", padx=18, pady=12)
    btn_acao = ttk.Button(rod, text="⬇ Baixar e instalar", style="Accent.TButton", command=acao)
    btn_acao.pack(side="left")
    btn_rem = ttk.Button(rod, text="Remover este modelo", command=remover)
    btn_rem.pack(side="left", padx=6)

    def fechar():
        if est["rodando"]:
            if not messagebox.askyesno("Busca por significado", "O download está em andamento. Cancelar e fechar?\n"
                                       "(Ele continua de onde parou na próxima vez.)", parent=win):
                return
            est["cancelar"] = True
        win.destroy()
    ttk.Button(rod, text="Fechar", command=fechar).pack(side="right")
    win.protocol("WM_DELETE_WINDOW", fechar)
    atualizar()
    _centro(win, master)
    win.grab_set()
    return win


# ══════════════════════════════════════════════════════════════════════════════
#  Assistente: descreve → a IA monta → a pessoa confere/edita → usa
# ══════════════════════════════════════════════════════════════════════════════
class AssistenteIA(tk.Toplevel):
    """Janela genérica do assistente.
    `gerar(descricao, progresso) -> (linhas: list[str], extras: dict)`;  `montar_extras(frame) -> dict de variáveis` (opcional);
    `ao_usar(linhas, extras_vars)` recebe o texto final (uma linha por item) e as variáveis dos campos extras."""

    def __init__(self, master, titulo, instrucao, exemplos, gerar, ao_usar, montar_extras=None, rotulo_resultado="Resultado (uma por linha — edite à vontade):"):
        super().__init__(master)
        self.master_, self.gerar_fn, self.ao_usar = master, gerar, ao_usar
        self.title(titulo)
        self.transient(master)
        self.geometry(f"{esc(760)}x{esc(640)}")
        self._versao = 0
        ttk.Label(self, text=titulo, style="Titulo.TLabel").pack(anchor="w", padx=16, pady=(12, 2))
        ttk.Label(self, text=instrucao, style="Suave.TLabel", wraplength=esc(720), justify="left").pack(anchor="w", padx=16)
        fr = ttk.Frame(self)
        fr.pack(fill="x", padx=16, pady=(8, 0))
        self.txt = tk.Text(fr, height=5, wrap="word", font=("Segoe UI", 10), undo=True)
        self.txt.pack(side="left", fill="x", expand=True)
        mb = ttk.Menubutton(fr, text="Exemplos")
        menu = tk.Menu(mb, tearoff=0)
        for ex in exemplos:
            menu.add_command(label=(ex[:70] + "…") if len(ex) > 70 else ex, command=lambda e=ex: (self.txt.delete("1.0", "end"), self.txt.insert("1.0", e)))
        mb["menu"] = menu
        mb.pack(side="left", padx=(8, 0), anchor="n")
        linha = ttk.Frame(self)
        linha.pack(fill="x", padx=16, pady=6)
        self.btn_gerar = ttk.Button(linha, text="✨ Gerar com IA", style="Accent.TButton", command=self.gerar)
        self.btn_gerar.pack(side="left")
        b_sem = ttk.Button(linha, text="Usar minhas linhas, sem IA", command=self.sem_ia)
        b_sem.pack(side="left", padx=8)
        ttk.Label(linha, text="(a IA local só é usada quando você clica em “Gerar”)", style="Suave.TLabel").pack(side="left")
        self.lbl = ttk.Label(self, text="", wraplength=esc(720), justify="left")
        self.lbl.pack(anchor="w", padx=16)
        self.barra = ttk.Progressbar(self, mode="indeterminate")
        ttk.Label(self, text=rotulo_resultado, font=(None, 9, "bold")).pack(anchor="w", padx=16, pady=(8, 0))
        fr2 = ttk.Frame(self)
        fr2.pack(fill="both", expand=True, padx=16, pady=4)
        self.res = tk.Text(fr2, height=10, wrap="none", font=("Consolas", 10), undo=True)
        sb = ttk.Scrollbar(fr2, command=self.res.yview)
        self.res.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.res.pack(side="left", fill="both", expand=True)
        self.extras = {}
        if montar_extras:
            fx = ttk.Frame(self)
            fx.pack(fill="x", padx=16)
            self.extras = montar_extras(fx, self)
        rod = ttk.Frame(self)
        rod.pack(fill="x", padx=16, pady=(6, 14))
        ttk.Button(rod, text="✔ Usar este resultado", style="Accent.TButton", command=self.usar).pack(side="right")
        ttk.Button(rod, text="Cancelar", command=self.fechar).pack(side="right", padx=8)
        self.bind("<Escape>", lambda e: self.fechar())
        self.protocol("WM_DELETE_WINDOW", self.fechar)
        _centro(self, master)
        self.txt.focus_set()

    def fechar(self):
        self._versao += 1                                         # ignora uma resposta que ainda esteja vindo
        self.destroy()

    def _msg(self, texto, cor=None):
        if self.winfo_exists():
            self.lbl.config(text=texto, foreground=cor or "")

    def sem_ia(self):
        linhas = [l.strip() for l in self.txt.get("1.0", "end").splitlines() if l.strip()]
        self.res.delete("1.0", "end")
        self.res.insert("1.0", "\n".join(linhas))
        self._msg("Usei exatamente as linhas que você escreveu (sem IA). Confira e clique em “Usar este resultado”.")

    def gerar(self):
        desc = self.txt.get("1.0", "end").strip()
        if not desc:
            self._msg("Escreva primeiro o que você quer (ou escolha um exemplo).", "#b45309")
            return
        if not IA.instalada():
            dialogo_instalar(self, ao_concluir=self.gerar)
            return
        self._versao += 1
        v = self._versao
        self.btn_gerar.config(state="disabled")
        self.barra.pack(fill="x", padx=16, pady=(0, 4), before=self.res.master)
        self.barra.start(12)
        self._msg("Pensando… (a 1ª vez carrega o modelo: pode levar de 10 a 60 segundos)")

        def trabalho():
            try:
                linhas, extras = self.gerar_fn(desc, lambda t: self.after(0, lambda: v == self._versao and self._msg(t)))
                erro = None
            except Exception as e:
                linhas, extras, erro = [], {}, str(e)

            def fim():
                if v != self._versao or not self.winfo_exists():
                    return
                self.barra.stop()
                self.barra.pack_forget()
                self.btn_gerar.config(state="normal")
                if erro:
                    self._msg("⚠ " + erro, "#b45309")
                    return
                self.res.delete("1.0", "end")
                self.res.insert("1.0", "\n".join(linhas))
                for k, val in (extras or {}).items():
                    var = self.extras.get(k)
                    if var is not None:
                        try:
                            var.set(val)
                        except Exception:
                            pass
                self._msg(f"✔ Pronto: {len(linhas)} item(ns). Confira, edite o que quiser e clique em “Usar este resultado”.", "#15803d")
            try:
                self.after(0, fim)
            except Exception:
                pass
        threading.Thread(target=trabalho, daemon=True).start()

    def usar(self):
        linhas = [l.strip() for l in self.res.get("1.0", "end").splitlines() if l.strip()]
        if not linhas:
            self._msg("Não há nada no resultado. Clique em “Gerar com IA” ou em “Usar minhas linhas”.", "#b45309")
            return
        if self.ao_usar(linhas, self.extras, self):
            self.fechar()


# ── regra de subpastas (Criar pastas) ────────────────────────────────────────────────────────────────────────────────
EXEMPLOS_REGRA = [
    "Pasta de cliente de escritório de advocacia com procuração e contrato, petições (iniciais e contestações), provas, decisões e financeiro",
    "Prontuário de colaborador com admissão, benefícios, contrato, documentos pessoais, ponto, férias, atestados e rescisão",
    "Pasta de obra com projetos, contratos, medições, notas fiscais com uma pasta por ano, fotos e documentos da prefeitura",
]


def assistente_regra(master, ao_usar):
    """`ao_usar(dict)` recebe {'nome', 'maiusculas', 'subpastas': [..]} já conferido pela pessoa."""
    def gerar(desc, progresso):
        r = IA.regra_de_pastas(desc, progresso)
        return r["pastas"], {"nome": r["nome"], "maiusculas": r["maiusculas"]}

    def extras(fx, jan):
        v_nome, v_mai = tk.StringVar(value=""), tk.BooleanVar(value=False)
        ttk.Label(fx, text="Nome da regra:").grid(row=0, column=0, sticky="w", pady=2)
        ttk.Entry(fx, textvariable=v_nome, width=40).grid(row=0, column=1, sticky="w", padx=6, pady=2)
        ttk.Checkbutton(fx, text="Nomes em MAIÚSCULAS", variable=v_mai).grid(row=0, column=2, padx=12)
        return {"nome": v_nome, "maiusculas": v_mai}

    def usar(linhas, ex, jan):
        nome = ex["nome"].get().strip()
        if not nome:
            messagebox.showinfo("Regra", "Dê um nome para a regra.", parent=jan)
            return False
        ao_usar({"nome": nome, "maiusculas": bool(ex["maiusculas"].get()), "subpastas": IA.limpar_lista(linhas)})
        return True
    return AssistenteIA(master, "✨ Montar a regra de subpastas com IA",
                        "Descreva em português as subpastas que cada pasta deve ter. A IA monta a lista; você confere e edita. "
                        "Use “/” para subpasta dentro de subpasta (ex.: Petições/Iniciais).", EXEMPLOS_REGRA, gerar, usar, extras,
                        "Subpastas (uma por linha — edite à vontade):")


# ── mapa de pastas (Enviar para as pastas) ───────────────────────────────────────────────────────────────────────────
EXEMPLOS_MAPA = [
    "Os prontuários ficam em Prontuários, separados em Ativos e Desligados. Em cada um tem uma pasta por colaborador, com o código e o nome, "
    "e dentro dela Benefícios, Contrato e Férias.",
    "Clientes: dentro da pasta Clientes tem uma pasta para cada cliente com o nome dele, e dentro dela Processos, Contratos e Financeiro.",
]


def assistente_mapa(master, ao_usar):
    """`ao_usar(lista_de_nos_raiz)` recebe os nós (mapa_pastas.novo_no) já com o caminho da pasta principal informado."""
    def gerar(desc, progresso):
        r = IA.mapa_de_pastas(desc, progresso)
        return r["caminhos"], {"padrao": r["padrao_pessoa"]}

    def extras(fx, jan):
        v_pad, v_pasta = tk.StringVar(value="{nome}"), tk.StringVar(value="")
        lbl = ttk.Label(fx, text="Pasta de cada pessoa se chama:")
        lbl.grid(row=0, column=0, sticky="w", pady=2)
        ttk.Combobox(fx, textvariable=v_pad, values=["{nome}", "{codigo} - {nome}", "{nome} - {codigo}"], width=24).grid(row=0, column=1, sticky="w", padx=6)
        lbl2 = ttk.Label(fx, text="Onde fica, na rede, a pasta principal:")
        lbl2.grid(row=1, column=0, sticky="w", pady=2)
        ttk.Entry(fx, textvariable=v_pasta, width=48).grid(row=1, column=1, sticky="we", padx=6)
        ttk.Button(fx, text="…", width=3, command=lambda: v_pasta.set(filedialog.askdirectory(parent=jan) or v_pasta.get())).grid(row=1, column=2)
        ttk.Label(fx, style="Suave.TLabel", text="Se o resultado tiver várias pastas principais, escolha a pasta que contém todas elas.").grid(
            row=2, column=0, columnspan=3, sticky="w")
        fx.columnconfigure(1, weight=1)
        return {"padrao": v_pad, "pasta": v_pasta}

    def usar(linhas, ex, jan):
        caminhos = IA.limpar_lista(linhas, 120)
        pasta = ex["pasta"].get().strip()
        if not pasta or not os.path.isdir(pasta):
            messagebox.showinfo("Mapa de pastas", "Escolha, no campo “Onde fica, na rede, a pasta principal”, uma pasta que exista.", parent=jan)
            return False
        nos = IA.arvore_do_mapa(caminhos, ex["padrao"].get().strip() or "{nome}", pasta)
        if not nos:
            messagebox.showinfo("Mapa de pastas", "Não consegui montar a árvore com essas linhas.", parent=jan)
            return False
        ao_usar(nos)
        return True
    return AssistenteIA(master, "✨ Montar o mapa de pastas com IA",
                        "Descreva como são as pastas da rede (ou cole a lista das pastas). Onde existe uma pasta para cada pessoa, escreva {pessoa} "
                        "nesse nível. A IA monta o mapa; você confere, ajusta e escolhe onde ele fica.", EXEMPLOS_MAPA, gerar, usar, extras,
                        "Pastas (uma por linha; {pessoa} = pasta de cada pessoa):")
