# -*- coding: utf-8 -*-
"""RECEITAS E LOTE: monte uma sequência de passos (remover, girar, numerar, reduzir, dividir…), salve com um nome
e aplique a TODOS os PDFs de uma pasta (ou aos arquivos que escolher) de uma vez. O original não é alterado
(a menos que você marque "sobrescrever"; aí o ↩ Desfazer volta tudo). A lógica está em receitas_motor.py."""
import copy
import json
import os
import re
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

from modulos_central import receitas_motor as rm
from modulos_central.nucleo import AbaBase, resolver_lista
from tema_central import esc


def _receita(nome, sufixo, *passos):
    return {"nome": nome, "sufixo": sufixo, "passos": [dict(p, params=dict(p["params"], **extra)) for p, extra in passos]}


def _padrao():
    P = rm.novo_passo
    return [
        _receita("Preparar para protocolo (sem brancas, numerar, reduzir)", "_protocolo",
                 (P("remover"), {"brancas": True}),
                 (P("numerar"), {"formato": "fls. {n}", "posicao": "sup_dir"}),
                 (P("reduzir"), {"dpi": 150, "qualidade": 70})),
        _receita("Frente e verso (completar com branca se ímpar)", "_fv", (P("branca_impar"), {})),
        _receita("Girar tudo 180°", "_girado", (P("girar"), {"graus": "180"})),
        _receita("Dividir em partes de até 5 MB", "_parte", (P("dividir"), {"modo": "mb", "mb": 5})),
        _receita("Carimbar “CÓPIA CONFERIDA” em todas as páginas", "_carimbado",
                 (P("carimbo"), {"texto": "CÓPIA CONFERIDA {DATA}", "posicao": "sup_esq", "caixa": True})),
    ]


class AbaReceitas(AbaBase):
    MULTI_ARQUIVOS = True

    def __init__(self, parent, config):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 4}
        self.receitas = copy.deepcopy(config.get("receitas") or _padrao())
        self.var_entrada = tk.StringVar(value=config.get("entrada", ""))
        self.var_saida = tk.StringVar(value=config.get("saida", ""))
        self.var_sub = tk.BooleanVar(value=config.get("subpastas", False))
        self.var_sobrescrever = tk.BooleanVar(value=config.get("sobrescrever", False))
        self.var_simular = tk.BooleanVar(value=config.get("simular", True))
        self.var_nome = tk.StringVar()
        self.var_sufixo = tk.StringVar()
        self._ri = None               # índice da receita aberta
        self._pi = None               # índice do passo aberto
        self._campos = {}             # chave do campo → (tipo, widget/var)
        self._travado = False         # evita regravar enquanto a tela é preenchida
        self._criar_layout()
        self._atualizar_lista_receitas(config.get("sel", 0))

    # ── interface ────────────────────────────────────────────────────────────
    def _criar_layout(self):
        # 1) receitas
        f1 = ttk.LabelFrame(self._conteudo, text=" 1) Receita ")
        f1.pack(fill="x", **self.pad)
        esq = ttk.Frame(f1)
        esq.pack(side="left", fill="y", padx=8, pady=6)
        self.lst_rec = tk.Listbox(esq, height=6, width=52, exportselection=False)
        self.lst_rec.pack(side="left")
        sb = ttk.Scrollbar(esq, orient="vertical", command=self.lst_rec.yview)
        sb.pack(side="left", fill="y")
        self.lst_rec.configure(yscrollcommand=sb.set)
        self.lst_rec.bind("<<ListboxSelect>>", self._escolheu_receita)
        col = ttk.Frame(f1)
        col.pack(side="left", fill="y", padx=4, pady=6)
        for txt, cmd in (("➕ Nova", self._nova_receita), ("⧉ Duplicar", self._duplicar_receita), ("🗑 Excluir", self._excluir_receita),
                         ("📥 Importar…", self._importar), ("📤 Exportar…", self._exportar)):
            ttk.Button(col, text=txt, command=cmd, width=13).pack(pady=1)
        dir_ = ttk.Frame(f1)
        dir_.pack(side="left", fill="both", expand=True, padx=8, pady=6)
        ttk.Label(dir_, text="Nome:").grid(row=0, column=0, sticky="w")
        ttk.Entry(dir_, textvariable=self.var_nome).grid(row=0, column=1, sticky="ew", padx=6, pady=2)
        ttk.Label(dir_, text="Final do nome do arquivo:").grid(row=1, column=0, sticky="w")
        ttk.Entry(dir_, textvariable=self.var_sufixo, width=16).grid(row=1, column=1, sticky="w", padx=6, pady=2)
        ttk.Label(dir_, style="Suave.TLabel", wraplength=esc(300), justify="left",
                  text="Ex.: “_protocolo” → ficha.pdf vira ficha_protocolo.pdf").grid(row=2, column=0, columnspan=2, sticky="w")
        dir_.columnconfigure(1, weight=1)
        self.var_nome.trace_add("write", self._nome_mudou)
        self.var_sufixo.trace_add("write", self._sufixo_mudou)

        # 2) passos
        f2 = ttk.LabelFrame(self._conteudo, text=" 2) Passos (aplicados nesta ordem) ")
        f2.pack(fill="x", **self.pad)
        e2 = ttk.Frame(f2)
        e2.pack(side="left", fill="y", padx=8, pady=6)
        self.lst_passos = tk.Listbox(e2, height=9, width=58, exportselection=False)
        self.lst_passos.pack(side="left")
        sb2 = ttk.Scrollbar(e2, orient="vertical", command=self.lst_passos.yview)
        sb2.pack(side="left", fill="y")
        self.lst_passos.configure(yscrollcommand=sb2.set)
        self.lst_passos.bind("<<ListboxSelect>>", self._escolheu_passo)
        c2 = ttk.Frame(f2)
        c2.pack(side="left", fill="y", padx=4, pady=6)
        mb = ttk.Menubutton(c2, text="➕ Adicionar passo", width=18)
        menu = tk.Menu(mb, tearoff=0)
        grupos = {}
        for tipo, info in rm.TIPOS.items():
            grupos.setdefault(info["grupo"], []).append(tipo)
        for g, tipos in grupos.items():
            sub = tk.Menu(menu, tearoff=0)
            for t in tipos:
                sub.add_command(label=rm.TIPOS[t]["rot"], command=lambda t=t: self._add_passo(t))
            menu.add_cascade(label=g, menu=sub)
        mb["menu"] = menu
        mb.pack(pady=1)
        ttk.Button(c2, text="⬆ Subir", command=lambda: self._mover_passo(-1), width=18).pack(pady=1)
        ttk.Button(c2, text="⬇ Descer", command=lambda: self._mover_passo(1), width=18).pack(pady=1)
        ttk.Button(c2, text="🗑 Tirar passo", command=self._tirar_passo, width=18).pack(pady=1)
        self.frm_form = ttk.LabelFrame(f2, text=" Ajustes do passo ")
        self.frm_form.pack(side="left", fill="both", expand=True, padx=8, pady=6)
        self.lbl_vazio = ttk.Label(self.frm_form, text="Escolha ou adicione um passo para ajustá-lo.", style="Suave.TLabel")
        self.lbl_vazio.pack(padx=10, pady=10)

        # 3) lote
        f3 = ttk.LabelFrame(self._conteudo, text=" 3) Aplicar em lote ")
        f3.pack(fill="x", **self.pad)
        self._criar_linha_selecao(f3, "PDFs (pasta ou arquivo):", self.var_entrada, 0, unico=False)
        self._botao_arquivos(f3, self.var_entrada, 0, 3)
        self._criar_linha_selecao(f3, "Pasta de saída:", self.var_saida, 1)
        op = ttk.Frame(f3)
        op.grid(row=2, column=0, columnspan=4, sticky="w", padx=10, pady=(2, 6))
        ttk.Checkbutton(op, text="Incluir subpastas", variable=self.var_sub).pack(side="left", padx=(0, 14))
        ttk.Checkbutton(op, text="Apenas SIMULAR (mostra o que seria feito)", variable=self.var_simular).pack(side="left", padx=(0, 14))
        ttk.Checkbutton(op, text="Sobrescrever os originais (o ↩ Desfazer volta)", variable=self.var_sobrescrever).pack(side="left")
        ttk.Label(f3, style="Suave.TLabel", text="Saída vazia = a mesma pasta de cada original.").grid(
            row=3, column=1, sticky="w", padx=10, pady=(0, 6))

        self.btn_executar = ttk.Button(self._conteudo, text="▶ Aplicar a receita em lote", command=self._clicou_executar)
        self.btn_executar.pack(pady=6)
        self._criar_area_log(height=10)

    # ── receitas ─────────────────────────────────────────────────────────────
    def _atualizar_lista_receitas(self, selecionar=0):
        self.lst_rec.delete(0, "end")
        for r in self.receitas:
            self.lst_rec.insert("end", r["nome"])
        if self.receitas:
            i = max(0, min(int(selecionar or 0), len(self.receitas) - 1))
            self.lst_rec.selection_set(i)
            self._abrir_receita(i)
        else:
            self._ri = None
            self._limpar_form()
            self.lst_passos.delete(0, "end")

    def _escolheu_receita(self, _e=None):
        s = self.lst_rec.curselection()
        if s:
            self._abrir_receita(s[0])

    def _abrir_receita(self, i):
        self._ri = i
        r = self.receitas[i]
        self._travado = True
        self.var_nome.set(r["nome"])
        self.var_sufixo.set(r.get("sufixo", "_editado"))
        self._travado = False
        self._pi = None
        self._atualizar_lista_passos()
        self._limpar_form()
        if r["passos"]:
            self.lst_passos.selection_set(0)
            self._abrir_passo(0)

    def _nome_mudou(self, *_):
        if self._travado or self._ri is None:
            return
        self.receitas[self._ri]["nome"] = self.var_nome.get()
        self.lst_rec.delete(self._ri)
        self.lst_rec.insert(self._ri, self.var_nome.get())
        self.lst_rec.selection_set(self._ri)

    def _sufixo_mudou(self, *_):
        if not self._travado and self._ri is not None:
            self.receitas[self._ri]["sufixo"] = self.var_sufixo.get()

    def _nova_receita(self):
        nome = simpledialog.askstring("Nova receita", "Nome da receita:", parent=self.winfo_toplevel())
        if nome and nome.strip():
            self.receitas.append({"nome": nome.strip(), "sufixo": "_editado", "passos": []})
            self._atualizar_lista_receitas(len(self.receitas) - 1)

    def _duplicar_receita(self):
        if self._ri is None:
            return
        r = copy.deepcopy(self.receitas[self._ri])
        r["nome"] += " (cópia)"
        self.receitas.append(r)
        self._atualizar_lista_receitas(len(self.receitas) - 1)

    def _excluir_receita(self):
        if self._ri is None:
            return
        if messagebox.askyesno("Excluir receita", f"Excluir a receita “{self.receitas[self._ri]['nome']}”?", parent=self.winfo_toplevel()):
            del self.receitas[self._ri]
            self._atualizar_lista_receitas(max(0, (self._ri or 0) - 1))

    def _exportar(self):
        if self._ri is None:
            return
        r = self.receitas[self._ri]
        arq = filedialog.asksaveasfilename(parent=self.winfo_toplevel(), defaultextension=".json", initialfile=re.sub(r'[\\/:*?"<>|]', "", r["nome"]) + ".json",
                                           filetypes=[("Receita", "*.json")])
        if arq:
            with open(arq, "w", encoding="utf-8") as f:
                json.dump(r, f, ensure_ascii=False, indent=2)
            self._log(f"📤 Receita exportada: {arq}")

    def _importar(self):
        arq = filedialog.askopenfilename(parent=self.winfo_toplevel(), filetypes=[("Receita", "*.json"), ("Todos", "*.*")])
        if not arq:
            return
        try:
            with open(arq, "r", encoding="utf-8-sig") as f:
                dados = json.load(f)
            lista = dados if isinstance(dados, list) else [dados]
            novas = [r for r in lista if isinstance(r, dict) and r.get("passos") is not None and r.get("nome")]
            if not novas:
                raise ValueError("o arquivo não parece ser uma receita")
        except Exception as e:
            messagebox.showerror("Importar", f"Não consegui ler a receita:\n{e}", parent=self.winfo_toplevel())
            return
        for r in novas:
            r.setdefault("sufixo", "_editado")
            self.receitas.append(r)
        self._atualizar_lista_receitas(len(self.receitas) - 1)
        self._log(f"📥 {len(novas)} receita(s) importada(s).")

    # ── passos ───────────────────────────────────────────────────────────────
    def _passos(self):
        return self.receitas[self._ri]["passos"] if self._ri is not None else []

    def _atualizar_lista_passos(self, manter=None):
        self.lst_passos.delete(0, "end")
        for i, p in enumerate(self._passos(), 1):
            self.lst_passos.insert("end", f"{i}. {rm.resumo(p)}")
        if manter is not None and 0 <= manter < len(self._passos()):
            self.lst_passos.selection_set(manter)

    def _escolheu_passo(self, _e=None):
        s = self.lst_passos.curselection()
        if s:
            self._abrir_passo(s[0])

    def _add_passo(self, tipo):
        if self._ri is None:
            messagebox.showinfo("Receitas", "Crie ou escolha uma receita primeiro.", parent=self.winfo_toplevel())
            return
        self._passos().append(rm.novo_passo(tipo))
        i = len(self._passos()) - 1
        self._atualizar_lista_passos(i)
        self._abrir_passo(i)

    def _mover_passo(self, d):
        i = self._pi
        ps = self._passos()
        if i is None or not (0 <= i + d < len(ps)):
            return
        ps[i], ps[i + d] = ps[i + d], ps[i]
        self._pi = i + d
        self._atualizar_lista_passos(self._pi)

    def _tirar_passo(self):
        i = self._pi
        if i is None:
            return
        del self._passos()[i]
        self._pi = None
        self._atualizar_lista_passos()
        self._limpar_form()

    # ── formulário do passo ──────────────────────────────────────────────────
    def _limpar_form(self):
        for w in self.frm_form.winfo_children():
            w.destroy()
        self._campos = {}
        self.lbl_vazio = ttk.Label(self.frm_form, text="Escolha ou adicione um passo para ajustá-lo.", style="Suave.TLabel")
        self.lbl_vazio.pack(padx=10, pady=10)

    def _abrir_passo(self, i):
        self._pi = i
        passo = self._passos()[i]
        info = rm.TIPOS.get(passo["tipo"])
        for w in self.frm_form.winfo_children():
            w.destroy()
        self._campos = {}
        if not info:
            ttk.Label(self.frm_form, text=f"Passo desconhecido: {passo['tipo']}").pack()
            return
        ttk.Label(self.frm_form, text=info["desc"], style="Suave.TLabel", wraplength=esc(420), justify="left").grid(
            row=0, column=0, columnspan=2, sticky="w", padx=8, pady=(4, 6))
        params = passo.setdefault("params", {})
        self._travado = True
        for r, c in enumerate(info["campos"], 1):
            k, tipo = c["k"], c["tipo"]
            valor = params.get(k, c.get("pad", ""))
            if tipo != "bool":
                ttk.Label(self.frm_form, text=c["rot"] + ":").grid(row=r, column=0, sticky="nw", padx=(8, 4), pady=3)
            if tipo == "texto":
                v = tk.StringVar(value=str(valor))
                v.trace_add("write", lambda *_: self._gravar())
                ttk.Entry(self.frm_form, textvariable=v, width=34).grid(row=r, column=1, sticky="ew", pady=3)
                self._campos[k] = ("texto", v)
            elif tipo == "multi":
                t = tk.Text(self.frm_form, height=3, width=34, font=("Segoe UI", 9))
                t.insert("1.0", str(valor))
                t.bind("<KeyRelease>", lambda e: self._gravar())
                t.grid(row=r, column=1, sticky="ew", pady=3)
                self._campos[k] = ("multi", t)
            elif tipo == "num":
                v = tk.StringVar(value=str(valor))
                v.trace_add("write", lambda *_: self._gravar())
                ttk.Spinbox(self.frm_form, from_=c.get("min", 0), to=c.get("max", 9999), textvariable=v, width=8).grid(row=r, column=1, sticky="w", pady=3)
                self._campos[k] = ("num", v)
            elif tipo == "bool":
                v = tk.BooleanVar(value=bool(valor))
                v.trace_add("write", lambda *_: self._gravar())
                ttk.Checkbutton(self.frm_form, text=c["rot"], variable=v).grid(row=r, column=0, columnspan=2, sticky="w", padx=8, pady=3)
                self._campos[k] = ("bool", v)
            elif tipo == "opcoes":
                rotulos = [rot for _v, rot in c["opcoes"]]
                atual = next((rot for val, rot in c["opcoes"] if str(val) == str(valor)), rotulos[0])
                v = tk.StringVar(value=atual)
                v.trace_add("write", lambda *_: self._gravar())
                ttk.Combobox(self.frm_form, textvariable=v, values=rotulos, state="readonly", width=32).grid(row=r, column=1, sticky="w", pady=3)
                self._campos[k] = ("opcoes", v, c["opcoes"])
            elif tipo == "cor":
                b = tk.Button(self.frm_form, text="   cor   ", bg=str(valor) or "#000000", fg="#ffffff", relief="flat")
                b.configure(command=lambda b=b, k=k: self._escolher_cor(b, k))
                b.grid(row=r, column=1, sticky="w", pady=3)
                self._campos[k] = ("cor", b)
            if c.get("ajuda"):
                ttk.Label(self.frm_form, text=c["ajuda"], style="Suave.TLabel", wraplength=esc(420)).grid(row=r, column=2, sticky="w", padx=6)
        self.frm_form.columnconfigure(1, weight=1)
        self._travado = False

    def _escolher_cor(self, botao, k):
        from tkinter import colorchooser
        nova = colorchooser.askcolor(color=botao.cget("bg"), parent=self.winfo_toplevel())[1]
        if nova:
            botao.configure(bg=nova)
            self._gravar()

    def _gravar(self):
        """Copia o que está na tela para o passo aberto e atualiza a lista."""
        if self._travado or self._pi is None or self._ri is None:
            return
        passo = self._passos()[self._pi]
        params = passo.setdefault("params", {})
        for k, dados in self._campos.items():
            tipo = dados[0]
            if tipo == "texto" or tipo == "bool":
                params[k] = dados[1].get()
            elif tipo == "multi":
                params[k] = dados[1].get("1.0", "end").strip("\n")
            elif tipo == "num":
                try:
                    params[k] = int(float(dados[1].get().replace(",", ".")))
                except ValueError:
                    pass
            elif tipo == "opcoes":
                rot = dados[1].get()
                params[k] = next((val for val, r in dados[2] if r == rot), "")
            elif tipo == "cor":
                params[k] = dados[1].cget("bg")
        sel = self._pi
        self.lst_passos.delete(sel)
        self.lst_passos.insert(sel, f"{sel + 1}. {rm.resumo(passo)}")
        self.lst_passos.selection_set(sel)

    # ── execução ─────────────────────────────────────────────────────────────
    def _listar_pdfs(self):
        valor = self.var_entrada.get().strip()
        pasta, lista = resolver_lista(valor)
        if lista is not None:
            return [p for p in lista if p.lower().endswith(".pdf")]
        if os.path.isfile(valor):
            return [valor] if valor.lower().endswith(".pdf") else []
        if not os.path.isdir(valor):
            return []
        achados = []
        if self.var_sub.get():
            for raiz, _d, nomes in os.walk(valor):
                achados += [os.path.join(raiz, n) for n in nomes if n.lower().endswith(".pdf")]
        else:
            achados = [os.path.join(valor, n) for n in os.listdir(valor)
                       if n.lower().endswith(".pdf") and os.path.isfile(os.path.join(valor, n))]
        return sorted(achados, key=lambda p: p.lower())

    def _clicou_executar(self):
        if self._ri is None:
            messagebox.showinfo("Receitas", "Escolha uma receita.", parent=self.winfo_toplevel())
            return
        erro = rm.validar(self._passos())
        if erro:
            messagebox.showwarning("Receita", erro, parent=self.winfo_toplevel())
            return
        pdfs = self._listar_pdfs()
        if not pdfs:
            messagebox.showwarning("Receitas", "Não encontrei PDFs na origem informada.", parent=self.winfo_toplevel())
            return
        if self.var_sobrescrever.get() and not self.var_simular.get():
            if not messagebox.askyesno("Sobrescrever originais",
                                       f"Os {len(pdfs)} arquivo(s) ORIGINAIS serão substituídos pelo resultado da receita.\n\n"
                                       "O ↩ Desfazer restaura tudo, mas confirme que é isso mesmo. Continuar?",
                                       icon="warning", parent=self.winfo_toplevel()):
                return
        self._iniciar_thread()

    def _processar(self):
        rec = copy.deepcopy(self.receitas[self._ri])
        pdfs = self._listar_pdfs()
        simular, sobrescrever = bool(self.var_simular.get()), bool(self.var_sobrescrever.get())
        saida_fixa = self.var_saida.get().strip()
        sufixo = rec.get("sufixo", "_editado")
        if sobrescrever and any(p["tipo"] == "dividir" for p in rec["passos"]):
            self._log("⚠ A receita divide em partes: não dá para sobrescrever o original; as partes vão para a pasta de saída.")
            sobrescrever = False
        self._log(f"🧪 Receita: {rec['nome']}   ·   {len(rec['passos'])} passo(s)   ·   {len(pdfs)} PDF(s)"
                  + ("   ·   SIMULAÇÃO (nada é gravado)" if simular else ""))
        ok = falhas = 0
        for n, arq in enumerate(pdfs, 1):
            if self._cancelado():
                self._log("⏹ Cancelado.")
                break
            self._set_status(f"{n}/{len(pdfs)}  {os.path.basename(arq)}")
            pasta = saida_fixa or os.path.dirname(arq)
            if not simular and not sobrescrever:
                os.makedirs(pasta, exist_ok=True)
            try:
                gerados = rm.processar_arquivo(rec["passos"], arq, pasta, sufixo, sobrescrever, simular, log=self._log,
                                               cancelado=self._cancelado)
                ok += 1 if gerados else 0
            except Exception as e:
                falhas += 1
                self._log(f"  ❌ {os.path.basename(arq)}: {e}")
        self._log(f"\n✨ Concluído — {ok} arquivo(s) processado(s)" + (f", {falhas} com erro" if falhas else "")
                  + ("." if simular else ". Use ↩ Desfazer se precisar voltar."))

    # ── persistência ─────────────────────────────────────────────────────────
    def obter_config(self):
        return {"receitas": self.receitas, "sel": self._ri or 0, "entrada": self._persistente(self.var_entrada),
                "saida": self.var_saida.get(), "subpastas": bool(self.var_sub.get()),
                "sobrescrever": bool(self.var_sobrescrever.get()), "simular": bool(self.var_simular.get())}
