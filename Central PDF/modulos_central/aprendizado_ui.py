# -*- coding: utf-8 -*-
"""Telas da Fase 4: CLASSIFICAR documentos pelo que o programa aprendeu, TREINAR (com pastas já organizadas ou com nomes
"Pessoa - TIPO.pdf") e ver/ajustar a MEMÓRIA. Tudo local, sem internet."""
import csv
import os
import re
import shutil
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from modulos_central import aprendizado as AP
from modulos_central.nucleo import AbaBase, esc, resolver_lista, nome_arquivo_seguro

EXTS_IMG = (".jpg", ".jpeg", ".png", ".tif", ".tiff")


def listar_documentos(valor, recursivo=False, imagens=False):
    """Caminhos dos PDFs (e imagens, se `imagens`) de uma pasta, de um arquivo ou de vários ('a|b|c')."""
    exts = (".pdf",) + (EXTS_IMG if imagens else ())
    pasta, lista = resolver_lista(valor)
    if lista is not None:
        return [p for p in lista if p.lower().endswith(exts)]
    pasta = (valor or "").strip()
    if os.path.isfile(pasta):
        return [pasta] if pasta.lower().endswith(exts) else []
    achados = []
    if os.path.isdir(pasta):
        if recursivo:
            for raiz, _ds, fs in os.walk(pasta):
                achados.extend(os.path.join(raiz, f) for f in sorted(fs) if f.lower().endswith(exts))
        else:
            achados = [os.path.join(pasta, f) for f in sorted(os.listdir(pasta)) if f.lower().endswith(exts)]
    return achados


def _caminho_livre(destino):
    base, ext = os.path.splitext(destino)
    cand, n = destino, 2
    while os.path.exists(cand):
        cand = f"{base} ({n}){ext}"
        n += 1
    return cand


def _tesseract(usar):
    if not usar:
        return None
    try:
        from modulos_central.nucleo import _achar_tesseract
        return _achar_tesseract()
    except Exception:
        return None


# ══════════════════════════════════════════════════════════════════════════════
#  1) CLASSIFICAR
# ══════════════════════════════════════════════════════════════════════════════
class AbaClassificar(AbaBase):
    """Lê os documentos, sugere o tipo de cada um (pelo que já aprendeu), deixa corrigir e, se quiser, renomeia ou separa em pastas."""
    EXTS_ACEITAS = (".pdf",) + EXTS_IMG
    MULTI_ARQUIVOS = True
    CORES = {AP.ST_CONFIANTE: "#15803d", AP.ST_REVISAR: "#b45309", AP.ST_DESCONHECIDO: "#6b7280", AP.ST_VAZIO: "#6b7280"}

    def __init__(self, parent, config):
        super().__init__(parent)
        self.var_entrada = tk.StringVar(value=config.get("entrada", ""))
        self.var_saida = tk.StringVar(value=config.get("saida", ""))
        self.var_paginas = tk.IntVar(value=int(config.get("paginas", 1)))
        self.var_ocr = tk.BooleanVar(value=config.get("ocr", False))
        self.var_sub = tk.BooleanVar(value=config.get("subpastas", False))
        self.var_resumo = tk.StringVar(value="")
        self.var_tipos_ia = tk.StringVar(value=config.get("tipos_ia", ""))
        self.res = []                 # [{caminho, rotulo, status, confianca, parecido, emissor, texto, editado}]
        self._modo = "analisar"
        self._criar_layout()
        self._resumo_memoria()
        self.bind("<Map>", lambda e: self._resumo_memoria())          # ao voltar para esta aba, mostra o que a memória tem agora

    def _criar_layout(self):
        f1 = ttk.LabelFrame(self._conteudo, text=" 1) Documentos para classificar ")
        f1.pack(fill="x", **self.pad)
        f1.columnconfigure(1, weight=1)
        self._criar_linha_selecao(f1, "Pasta (ou 📄 arquivos):", self.var_entrada, 0)
        b = ttk.Button(f1, text="📄", width=3, command=self._escolher_arquivos)
        b.grid(row=0, column=3, **self.pad)
        op = ttk.Frame(f1)
        op.grid(row=1, column=0, columnspan=4, sticky="w", padx=10, pady=(0, 6))
        ttk.Checkbutton(op, text="Incluir subpastas", variable=self.var_sub).pack(side="left")
        ttk.Label(op, text="   Páginas lidas de cada PDF:").pack(side="left")
        ttk.Spinbox(op, from_=1, to=5, width=3, textvariable=self.var_paginas).pack(side="left", padx=4)
        c = ttk.Checkbutton(op, text="Ler escaneados com OCR (mais lento)", variable=self.var_ocr)
        c.pack(side="left", padx=(12, 0))
        self._tooltip(c, "Páginas sem texto digital passam pelo OCR. Sem isto, documentos escaneados ficam sem sugestão.")
        ttk.Label(f1, textvariable=self.var_resumo, style="Suave.TLabel", wraplength=esc(800), justify="left").grid(
            row=2, column=0, columnspan=4, sticky="w", padx=10, pady=(0, 6))

        fb = ttk.Frame(self._conteudo)
        fb.pack(fill="x", padx=10, pady=(2, 2))
        self.btn_executar = ttk.Button(fb, text="🔎 Analisar", command=self._analisar)
        self.btn_executar.pack(side="left")
        ttk.Label(fb, text="  Clique 2 vezes na coluna “Tipo sugerido” para corrigir; depois use “Aprender com esta lista”.",
                  style="Suave.TLabel").pack(side="left")

        fr = ttk.Frame(self._conteudo)
        fr.pack(fill="both", expand=True, padx=10, pady=4)
        cols = (("arq", "Arquivo", 250), ("tipo", "Tipo sugerido", 150), ("conf", "Confiança", 80), ("status", "Situação", 100),
                ("emissor", "Emissor", 190), ("parecido", "Parecido com", 170))
        self.tv = ttk.Treeview(fr, columns=[c[0] for c in cols], show="headings", height=11, selectmode="extended")
        for k, t, w in cols:
            self.tv.heading(k, text=t)
            self.tv.column(k, width=esc(w), anchor="w", stretch=(k == "parecido"))
        sb = ttk.Scrollbar(fr, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tv.pack(side="left", fill="both", expand=True)
        for st, cor in self.CORES.items():
            self.tv.tag_configure(st, foreground=cor)
        self.tv.tag_configure("editado", foreground="#1d4ed8")
        self.tv.bind("<Double-1>", self._editar)

        ac = ttk.LabelFrame(self._conteudo, text=" 2) Depois de revisar ")
        ac.pack(fill="x", **self.pad)
        lin = ttk.Frame(ac)
        lin.pack(fill="x", padx=8, pady=6)
        for rot, cmd, dica in (
                ("✔ Aprender com esta lista", self._aprender, "Guarda cada documento com o tipo mostrado (inclusive as suas correções). Da próxima vez o programa acerta mais."),
                ("✏ Renomear: “Nome - TIPO”", self._renomear, "Acrescenta o tipo no fim do nome do arquivo (nunca sobrescreve; dá para desfazer)."),
                ("📁 Separar em subpastas por tipo", self._mover, "Move cada arquivo para uma subpasta com o nome do tipo (nunca sobrescreve; dá para desfazer)."),
                ("💾 Exportar lista (CSV)", self._csv, "Grava a lista (arquivo, tipo, confiança, emissor) numa planilha.")):
            b = ttk.Button(lin, text=rot, command=cmd)
            b.pack(side="left", padx=(0, 6))
            self._tooltip(b, dica)
        l3 = ttk.Frame(ac)
        l3.pack(fill="x", padx=8, pady=(0, 4))
        b_ia = ttk.Button(l3, text="🤖 Perguntar à IA nos sem tipo / a revisar", command=self._perguntar_ia)
        b_ia.pack(side="left")
        self._tooltip(b_ia, "IA local opcional: dá uma segunda opinião sobre os documentos que a memória não reconheceu. Você confere antes de aprender.")
        ttk.Label(l3, text="  Tipos possíveis (opcional, separe por vírgula; vazio = os da memória):").pack(side="left")
        ttk.Entry(l3, textvariable=self.var_tipos_ia, width=34).pack(side="left", padx=4)
        l2 = ttk.Frame(ac)
        l2.pack(fill="x", padx=8, pady=(0, 6))
        ttk.Label(l2, text="Pasta de saída para “Separar” (vazia = dentro da própria pasta do arquivo):").pack(side="left")
        ttk.Entry(l2, textvariable=self.var_saida, width=34).pack(side="left", padx=6)
        ttk.Button(l2, text="…", width=3, command=lambda: self.var_saida.set(filedialog.askdirectory() or self.var_saida.get())).pack(side="left")
        self._criar_area_log(height=6)

    # ── entrada ──────────────────────────────────────────────────────────────
    def _escolher_arquivos(self):
        arqs = filedialog.askopenfilenames(filetypes=[("PDF e imagens", "*.pdf *.jpg *.jpeg *.png *.tif *.tiff")])
        if arqs:
            self.var_entrada.set("|".join(arqs))

    def _resumo_memoria(self):
        try:
            m = AP.Memoria()
            try:
                rot = m.rotulos()
                tot = sum(rot.values())
            finally:
                m.fechar()
            if not tot:
                self.var_resumo.set("A memória está vazia: use a aba “Treinar” (ou corrija e aprenda por aqui) para o programa conhecer seus tipos de documento.")
            else:
                self.var_resumo.set(f"Memória: {tot} exemplo(s) de {len(rot)} tipo(s): " + ", ".join(f"{r} ({n})" for r, n in list(rot.items())[:8])
                                    + (" …" if len(rot) > 8 else ""))
        except Exception as e:
            self.var_resumo.set(f"(memória indisponível: {str(e)[:60]})")

    # ── análise (em segundo plano) ───────────────────────────────────────────
    def _analisar(self):
        self._modo = "analisar"
        self._iniciar_thread()

    def _processar(self):
        self.btn_executar.config(state="disabled")
        try:
            if self._modo == "analisar":
                self._fazer_analise()
            elif self._modo == "ia":
                self._fazer_ia()
            else:
                self._fazer_acao(self._modo)
        finally:
            self.btn_executar.config(state="normal")
            self._modo = "analisar"

    def _fazer_analise(self):
        docs = listar_documentos(self.var_entrada.get(), self.var_sub.get(), self.var_ocr.get())
        if not docs:
            self._log("⚠️ Nenhum PDF encontrado. Escolha uma pasta ou arquivos.")
            return
        m = AP.Memoria()
        try:
            if m.total() == 0:
                self._log("⚠️ A memória está vazia — as sugestões ficarão em branco. Use a aba “Treinar” primeiro, ou classifique abaixo e clique em “Aprender com esta lista”.")
            tess = _tesseract(self.var_ocr.get())
            res = []
            for i, cam in enumerate(docs, 1):
                if self._cancelado():
                    self._log("⏹ Cancelado.")
                    break
                self._set_status(f"Documento {i}/{len(docs)}")
                try:
                    texto = AP.ler_texto(cam, self.var_paginas.get(), self.var_ocr.get(), tess)
                    p = m.prever(texto)
                except Exception as e:
                    self._log(f"   ⚠ {os.path.basename(cam)}: {str(e)[:100]}")
                    texto, p = "", {"rotulo": "", "status": AP.ST_VAZIO, "confianca": 0.0, "parecido_com": "", "emissor": "", "alternativas": []}
                res.append({"caminho": cam, "rotulo": p["rotulo"] if p["status"] != AP.ST_DESCONHECIDO else "", "sugerido": p["rotulo"],
                            "status": p["status"], "confianca": p["confianca"], "parecido": p["parecido_com"], "emissor": p["emissor"],
                            "alternativas": [a[0] for a in p["alternativas"]], "texto": texto, "editado": False})
        finally:
            m.fechar()
        self.res = res
        n_ok = sum(1 for r in res if r["status"] == AP.ST_CONFIANTE)
        n_rev = sum(1 for r in res if r["status"] == AP.ST_REVISAR)
        self._log(f"✨ {len(res)} documento(s): {n_ok} com sugestão confiante, {n_rev} para revisar, {len(res) - n_ok - n_rev} sem sugestão.")
        try:
            self.after(0, self._mostrar)
        except Exception:
            pass

    def _mostrar(self):
        self.tv.delete(*self.tv.get_children())
        for i, r in enumerate(self.res):
            tags = ("editado",) if r["editado"] else ((AP.ST_REVISAR,) if r["status"] == "IA" else (r["status"],))
            conf = f"{round(r['confianca'] * 100)}%" if r["rotulo"] and not r["editado"] else ("" if not r["editado"] else "✎")
            if r["status"] == "IA" and not r["editado"]:
                conf = "IA"
            self.tv.insert("", "end", iid=str(i), tags=tags, values=(
                os.path.basename(r["caminho"]), r["rotulo"], conf, "corrigido" if r["editado"] else r["status"], r["emissor"], r["parecido"]))

    # ── segunda opinião da IA local (opcional) ───────────────────────────────
    def _perguntar_ia(self):
        if not self.res:
            messagebox.showinfo("IA", "Analise os documentos primeiro.", parent=self.winfo_toplevel())
            return
        from modulos_central import ia_local
        if not ia_local.instalada():
            from modulos_central import ia_ui
            ia_ui.dialogo_instalar(self.winfo_toplevel(), ao_concluir=self._perguntar_ia)
            return
        self._modo = "ia"
        self._iniciar_thread()

    def _tipos_para_ia(self):
        digitados = [t.strip() for t in self.var_tipos_ia.get().split(",") if t.strip()]
        m = AP.Memoria()
        try:
            conhecidos = {r: m.palavras_chave(r, 8) for r in m.rotulos()}
        finally:
            m.fechar()
        if digitados:
            return [(t, conhecidos.get(t, [])) for t in digitados]
        return [(r, p) for r, p in conhecidos.items()]

    def _fazer_ia(self):
        from modulos_central import ia_local
        tipos = self._tipos_para_ia()
        if not tipos:
            self._log("⚠️ A IA precisa saber os tipos possíveis: ensine a memória (aba Treinar) ou escreva os tipos no campo ao lado, separados por vírgula.")
            return
        alvos = [r for r in self.res if r["status"] in (AP.ST_DESCONHECIDO, AP.ST_REVISAR, AP.ST_VAZIO) and not r["editado"] and r["texto"].strip()]
        if not alvos:
            self._log("ℹ Não há documento sem tipo (ou a revisar) com texto para perguntar. Escaneados? Marque “Ler escaneados com OCR” e analise de novo.")
            return
        self._log(f"🤖 Perguntando à IA local sobre {len(alvos)} documento(s)… (a 1ª resposta demora: o modelo está carregando)")
        feitos = 0
        for i, r in enumerate(alvos, 1):
            if self._cancelado():
                self._log("⏹ Cancelado.")
                break
            self._set_status(f"IA: documento {i}/{len(alvos)}")
            try:
                resp = ia_local.tipo_do_documento(r["texto"], tipos)
            except Exception as e:
                self._log(f"   ❌ {str(e)[:200]}")
                break
            if resp["tipo"] != "OUTRO":
                r.update(rotulo=resp["tipo"], status="IA", confianca=0.0, parecido="IA: " + resp["motivo"])
                feitos += 1
                self._log(f"   🤖 {os.path.basename(r['caminho'])}  →  {resp['tipo']}   ({resp['motivo']})")
            else:
                self._log(f"   ·  {os.path.basename(r['caminho'])}: a IA disse que não é de nenhum desses tipos.")
        self._log(f"✨ A IA sugeriu tipo para {feitos} de {len(alvos)} documento(s). Confira (laranja) e use “Aprender com esta lista” para ensinar a memória.")
        try:
            self.after(0, self._mostrar)
        except Exception:
            pass

    def _editar(self, ev):
        iid = self.tv.identify_row(ev.y)
        if not iid or self.tv.identify_column(ev.x) != "#2":
            return
        r = self.res[int(iid)]
        caixa = self.tv.bbox(iid, "#2")
        if not caixa:
            return
        x, y, w, h = caixa
        m = AP.Memoria()
        try:
            opcoes = list(m.rotulos())
        finally:
            m.fechar()
        for a in r.get("alternativas", []):
            if a not in opcoes:
                opcoes.append(a)
        cb = ttk.Combobox(self.tv, values=opcoes)
        cb.place(x=x, y=y, width=max(w, esc(170)), height=h)
        cb.set(r["rotulo"])
        cb.focus_set()
        feito = {"v": False}

        def fechar(gravar):
            if feito["v"]:
                return
            feito["v"] = True
            novo = re.sub(r"\s+", " ", cb.get()).strip()
            cb.destroy()
            if gravar and novo != r["rotulo"]:
                r["rotulo"], r["editado"] = novo, True
                if not novo:
                    r["editado"] = False
                self._mostrar()
        cb.bind("<Return>", lambda e: fechar(True))
        cb.bind("<<ComboboxSelected>>", lambda e: fechar(True))
        cb.bind("<FocusOut>", lambda e: fechar(True))
        cb.bind("<Escape>", lambda e: fechar(False))

    # ── ações ────────────────────────────────────────────────────────────────
    def _com_tipo(self):
        return [r for r in self.res if r["rotulo"]]

    def _aprender(self):
        itens = self._com_tipo()
        if not itens:
            messagebox.showinfo("Aprender", "Nenhum documento com tipo. Analise e/ou corrija a coluna “Tipo sugerido” antes.", parent=self.winfo_toplevel())
            return
        novos = corr = igual = vazio = 0
        m = AP.Memoria()
        try:
            for r in itens:
                s = m.adicionar(r["rotulo"], r["texto"], origem=r["caminho"])
                novos += s == "novo"
                corr += s == "corrigido"
                igual += s == "igual"
                vazio += s == "vazio"
            ava = m.avaliar()
        finally:
            m.fechar()
        self._resumo_memoria()
        msg = f"✔ Aprendi: {novos} novo(s), {corr} corrigido(s), {igual} já conhecido(s)" + (f", {vazio} sem texto (não aprendidos)" if vazio else "") + "."
        if ava["acuracia"] is not None:
            msg += f"  Acerto estimado da memória: {round(ava['acuracia'] * 100)}%."
        self._log(msg)
        self._set_status("Memória atualizada")

    def _renomear(self):
        self._pedir_acao("renomear", "Renomear",
                         "Acrescentar “ - TIPO” no fim do nome dos arquivos que têm tipo?\n\nNunca sobrescreve; depois dá para desfazer pelo botão ↩ Desfazer.")

    def _mover(self):
        self._pedir_acao("mover", "Separar", "Mover os arquivos que têm tipo para subpastas com o nome do tipo?\n\nNunca sobrescreve; dá para desfazer.")

    def _pedir_acao(self, modo, titulo, texto):
        if not self._com_tipo():
            messagebox.showinfo(titulo, "Nenhum documento com tipo. Analise e/ou corrija a coluna “Tipo sugerido” antes.", parent=self.winfo_toplevel())
            return
        if not messagebox.askyesno(titulo, texto, parent=self.winfo_toplevel()):
            return
        self._modo = modo
        self._iniciar_thread()

    def _fazer_acao(self, modo):
        feitos = 0
        for r in self._com_tipo():
            if self._cancelado():
                break
            cam = r["caminho"]
            if not os.path.isfile(cam):
                self._log(f"   ⚠ {os.path.basename(cam)} não existe mais.")
                continue
            rot = nome_arquivo_seguro(r["rotulo"])
            if not rot:
                continue
            pasta, nome = os.path.split(cam)
            stem, ext = os.path.splitext(nome)
            try:
                if modo == "renomear":
                    if stem.lower().endswith(" - " + rot.lower()):
                        continue
                    novo = _caminho_livre(os.path.join(pasta, f"{stem} - {rot}{ext}"))
                else:
                    base = self.var_saida.get().strip() or pasta
                    os.makedirs(os.path.join(base, rot), exist_ok=True)
                    novo = _caminho_livre(os.path.join(base, rot, nome))
                shutil.move(cam, novo) if modo == "mover" else os.rename(cam, novo)
                self._log(f"   ✓ {nome}  →  {os.path.relpath(novo, pasta) if modo == 'mover' and novo.startswith(pasta) else os.path.basename(novo)}")
                r["caminho"] = novo
                feitos += 1
            except Exception as e:
                self._log(f"   ❌ {nome}: {str(e)[:100]}")
        self._log(f"✨ {feitos} arquivo(s) {'renomeado(s)' if modo == 'renomear' else 'movido(s)'}.")
        try:
            self.after(0, self._mostrar)
        except Exception:
            pass

    def _csv(self):
        if not self.res:
            messagebox.showinfo("Exportar", "Analise os documentos primeiro.", parent=self.winfo_toplevel())
            return
        destino = filedialog.asksaveasfilename(parent=self.winfo_toplevel(), defaultextension=".csv", initialfile="classificacao.csv",
                                               filetypes=[("CSV", "*.csv")])
        if not destino:
            return
        with open(destino, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["arquivo", "tipo", "confianca", "situacao", "emissor", "parecido_com", "caminho"])
            for r in self.res:
                w.writerow([os.path.basename(r["caminho"]), r["rotulo"], f"{round(r['confianca'] * 100)}%" if r["rotulo"] else "",
                            "corrigido" if r["editado"] else r["status"], r["emissor"], r["parecido"], r["caminho"]])
        self._log(f"💾 Lista gravada em {destino}")

    def obter_config(self) -> dict:
        return {"entrada": self._persistente(self.var_entrada), "saida": self.var_saida.get(), "paginas": self.var_paginas.get(),
                "ocr": self.var_ocr.get(), "subpastas": self.var_sub.get(), "tipos_ia": self.var_tipos_ia.get()}

    def _pasta_destino_atual(self):
        return self.var_saida.get().strip() or resolver_lista(self.var_entrada.get())[0]


# ══════════════════════════════════════════════════════════════════════════════
#  2) TREINAR
# ══════════════════════════════════════════════════════════════════════════════
class AbaTreinar(AbaBase):
    """Ensina a memória com documentos que você JÁ organizou: pastas por tipo, ou arquivos chamados “Pessoa - TIPO.pdf”."""
    EXTS_ACEITAS = ()
    MULTI_ARQUIVOS = False

    def __init__(self, parent, config):
        super().__init__(parent)
        self.var_entrada = tk.StringVar(value=config.get("entrada", ""))
        self.var_modo = tk.StringVar(value=config.get("modo", "pastas"))
        self.var_paginas = tk.IntVar(value=int(config.get("paginas", 1)))
        self.var_ocr = tk.BooleanVar(value=config.get("ocr", False))
        self.var_max = tk.IntVar(value=int(config.get("max_por_tipo", 60)))
        self._criar_layout()

    def aceita_arquivos(self):
        return True

    def receber_arquivos(self, caminhos):
        pastas = [p for p in caminhos if os.path.isdir(p)]
        if not pastas:
            raise ValueError("Arraste uma PASTA (com subpastas por tipo, ou com arquivos “Pessoa - TIPO.pdf”).")
        self.var_entrada.set(pastas[0])
        return f"Pasta “{os.path.basename(pastas[0])}” pronta para treinar."

    def _criar_layout(self):
        f1 = ttk.LabelFrame(self._conteudo, text=" Pasta com documentos já organizados ")
        f1.pack(fill="x", **self.pad)
        f1.columnconfigure(1, weight=1)
        self._criar_linha_selecao(f1, "Pasta:", self.var_entrada, 0)
        f2 = ttk.LabelFrame(self._conteudo, text=" Como o programa descobre o tipo de cada arquivo ")
        f2.pack(fill="x", **self.pad)
        ttk.Radiobutton(f2, text="Cada SUBPASTA é um tipo  (ex.: Atestados\\, Laudos\\, Contratos\\ — o nome da subpasta vira o tipo)",
                        value="pastas", variable=self.var_modo).pack(anchor="w", padx=10, pady=(6, 2))
        ttk.Radiobutton(f2, text="O fim do nome do arquivo é o tipo  (ex.: “Maria Souza - ATESTADO.pdf” → tipo ATESTADO)",
                        value="nome", variable=self.var_modo).pack(anchor="w", padx=10, pady=(0, 6))
        f3 = ttk.Frame(self._conteudo)
        f3.pack(fill="x", padx=10, pady=2)
        ttk.Label(f3, text="Páginas lidas de cada PDF:").pack(side="left")
        ttk.Spinbox(f3, from_=1, to=5, width=3, textvariable=self.var_paginas).pack(side="left", padx=4)
        ttk.Label(f3, text="   No máximo por tipo:").pack(side="left")
        ttk.Spinbox(f3, from_=5, to=1000, increment=5, width=5, textvariable=self.var_max).pack(side="left", padx=4)
        ttk.Checkbutton(f3, text="Ler escaneados com OCR (mais lento)", variable=self.var_ocr).pack(side="left", padx=(12, 0))
        ttk.Label(self._conteudo, style="Suave.TLabel", wraplength=esc(800), justify="left", text=(
            "Pasta/tipo com poucos exemplos já ajuda: 3 a 5 documentos de cada tipo (de emissores diferentes) costumam bastar. "
            "O que já foi aprendido não é lido de novo; o que mudou de tipo é corrigido.")).pack(anchor="w", padx=10, pady=(2, 4))
        self.btn_executar = ttk.Button(self._conteudo, text="🧠 Aprender com esta pasta", command=self._iniciar_thread)
        self.btn_executar.pack(pady=6)
        self._criar_area_log(height=12)

    def _rotulo_do_nome(self, nome):
        stem = os.path.splitext(nome)[0]
        if " - " not in stem:
            return ""
        return re.sub(r"\s*\(\d+\)$", "", stem.rsplit(" - ", 1)[1]).strip()

    def _processar(self):
        self.btn_executar.config(state="disabled")
        try:
            raiz = self.var_entrada.get().strip()
            if not os.path.isdir(raiz):
                self._log("❌ Escolha uma pasta.")
                return
            # lista (caminho, tipo)
            itens = []
            if self.var_modo.get() == "pastas":
                for sub in sorted(os.listdir(raiz)):
                    p = os.path.join(raiz, sub)
                    if os.path.isdir(p):
                        itens.extend((c, sub) for c in listar_documentos(p, True, self.var_ocr.get()))
                if not itens:
                    self._log("⚠️ Não achei PDFs dentro de subpastas. (Se os arquivos estão soltos, use “O fim do nome do arquivo é o tipo”.)")
                    return
            else:
                for c in listar_documentos(raiz, True, self.var_ocr.get()):
                    r = self._rotulo_do_nome(os.path.basename(c))
                    if r:
                        itens.append((c, r))
                if not itens:
                    self._log("⚠️ Nenhum arquivo no formato “Pessoa - TIPO.pdf”.")
                    return
            limite = max(1, self.var_max.get())
            por_tipo, escolhidos = {}, []
            for c, r in itens:                         # no máximo N por tipo: espalha pelos arquivos para pegar emissores diferentes
                por_tipo.setdefault(r, []).append(c)
            for r, lst in por_tipo.items():
                passo = max(1, len(lst) // limite)
                escolhidos.extend((c, r) for c in lst[::passo][:limite])
            self._log(f"🧠 Lendo {len(escolhidos)} documento(s) de {len(por_tipo)} tipo(s)…")
            tess = _tesseract(self.var_ocr.get())
            m = AP.Memoria()
            cont = {"novo": 0, "corrigido": 0, "igual": 0, "vazio": 0}
            try:
                for i, (c, r) in enumerate(escolhidos, 1):
                    if self._cancelado():
                        self._log("⏹ Cancelado.")
                        break
                    self._set_status(f"Documento {i}/{len(escolhidos)}")
                    try:
                        if m.con.execute("SELECT 1 FROM exemplos WHERE modelo=? AND chave=? AND rotulo=?",
                                         (m.modelo, m.chave_do_arquivo(c), r)).fetchone():
                            cont["igual"] += 1
                            continue
                        s = m.adicionar(r, AP.ler_texto(c, self.var_paginas.get(), self.var_ocr.get(), tess), origem=c)
                        cont[s] += 1
                        if s == "vazio":
                            self._log(f"   ⚠ {os.path.basename(c)}: sem texto (use OCR)")
                    except Exception as e:
                        self._log(f"   ⚠ {os.path.basename(c)}: {str(e)[:90]}")
                ava = m.avaliar()
                rot = m.rotulos()
            finally:
                m.fechar()
            self._log(f"✨ {cont['novo']} novo(s), {cont['corrigido']} corrigido(s), {cont['igual']} já conhecido(s), {cont['vazio']} sem texto.")
            self._log("   Memória agora: " + ", ".join(f"{k} ({v})" for k, v in rot.items()))
            if ava["acuracia"] is not None:
                self._log(f"   Acerto estimado (testando cada exemplo contra os outros): {round(ava['acuracia'] * 100)}%  em {ava['testados']} teste(s).")
            else:
                self._log("   (Ainda não dá para estimar o acerto: precisa de 2 ou mais exemplos por tipo.)")
        finally:
            self.btn_executar.config(state="normal")

    def obter_config(self) -> dict:
        return {"entrada": self.var_entrada.get(), "modo": self.var_modo.get(), "paginas": self.var_paginas.get(),
                "ocr": self.var_ocr.get(), "max_por_tipo": self.var_max.get()}

    def _pasta_destino_atual(self):
        return self.var_entrada.get().strip()


# ══════════════════════════════════════════════════════════════════════════════
#  3) MEMÓRIA
# ══════════════════════════════════════════════════════════════════════════════
class AbaMemoria(AbaBase):
    """O que o programa aprendeu: tipos, quantos exemplos, quanto acerta, palavras que ele usa e emissores conhecidos."""
    EXTS_ACEITAS = ()

    def __init__(self, parent, config):
        super().__init__(parent)
        self.var_resumo = tk.StringVar(value="")
        self._criar_layout()
        self.bind("<Map>", lambda e: self.atualizar())

    def aceita_arquivos(self):
        return False

    def _criar_layout(self):
        top = ttk.Frame(self._conteudo)
        top.pack(fill="x", padx=10, pady=(8, 2))
        ttk.Label(top, textvariable=self.var_resumo, wraplength=esc(800), justify="left").pack(side="left")
        fr = ttk.Frame(self._conteudo)
        fr.pack(fill="both", expand=True, padx=10, pady=4)
        cols = (("tipo", "Tipo", 200), ("n", "Exemplos", 80), ("acerto", "Acerto estimado", 120), ("palavras", "Palavras que o identificam", 420))
        self.tv = ttk.Treeview(fr, columns=[c[0] for c in cols], show="headings", height=9, selectmode="browse")
        for k, t, w in cols:
            self.tv.heading(k, text=t)
            self.tv.column(k, width=esc(w), anchor="w", stretch=(k == "palavras"))
        sb = ttk.Scrollbar(fr, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tv.pack(side="left", fill="both", expand=True)
        bt = ttk.Frame(self._conteudo)
        bt.pack(fill="x", padx=10, pady=(0, 4))
        for rot, cmd in (("↻ Atualizar", self.atualizar), ("✏ Renomear tipo…", self._renomear), ("🗑 Esquecer tipo", self._esquecer),
                         ("⤓ Exportar memória…", self._exportar), ("⤒ Importar memória…", self._importar), ("🧹 Apagar tudo", self._apagar_tudo)):
            ttk.Button(bt, text=rot, command=cmd).pack(side="left", padx=(0, 6))
        ttk.Label(self._conteudo, text="Emissores já vistos (quem manda cada tipo de documento):", style="Suave.TLabel").pack(anchor="w", padx=10)
        self.txt_emi = tk.Text(self._conteudo, height=6, font=("Segoe UI", 9), state="disabled", relief="flat")
        self.txt_emi.pack(fill="x", padx=10, pady=(0, 6))
        self._criar_area_log(height=4)

    def atualizar(self):
        self.tv.delete(*self.tv.get_children())
        try:
            m = AP.Memoria()
            try:
                rot = m.rotulos()
                ava = m.avaliar() if rot else {"acuracia": None, "por_rotulo": {}, "testados": 0, "confusoes": []}
                for r, n in rot.items():
                    ac = ava["por_rotulo"].get(r)
                    self.tv.insert("", "end", iid=r, values=(r, n, f"{round(100 * ac[0] / ac[1])}% ({ac[0]}/{ac[1]})" if ac else "— (precisa de 2+)",
                                                             ", ".join(m.palavras_chave(r, 8))))
                emi = m.emissores()[:12]
                confusoes = ava["confusoes"]
            finally:
                m.fechar()
        except Exception as e:
            self.var_resumo.set(f"Memória indisponível: {e}")
            return
        total = sum(rot.values())
        txt = f"{total} exemplo(s) em {len(rot)} tipo(s)."
        if ava["acuracia"] is not None:
            txt += f"  Acerto estimado: {round(ava['acuracia'] * 100)}% (cada exemplo testado contra os demais)."
        if confusoes:
            txt += "  Mais confundidos: " + "; ".join(f"{a} → {b} ({n}x)" for (a, b), n in confusoes[:3]) + ". Acrescente exemplos desses tipos."
        self.var_resumo.set(txt if total else "A memória está vazia. Use a aba “Treinar” ou corrija e aprenda na aba “Classificar”.")
        self.txt_emi.config(state="normal")
        self.txt_emi.delete("1.0", "end")
        for nome, cont in emi:
            self.txt_emi.insert("end", f"• {nome}:  " + ", ".join(f"{r} ({n})" for r, n in cont.items()) + "\n")
        if not emi:
            self.txt_emi.insert("end", "(nenhum emissor reconhecido ainda — o programa procura CNPJ e nomes como “Clínica…”, “Hospital…”, “… Ltda” no começo do documento)")
        self.txt_emi.config(state="disabled")

    def _selecionado(self):
        sel = self.tv.selection()
        if not sel:
            messagebox.showinfo("Memória", "Clique num tipo da lista.", parent=self.winfo_toplevel())
            return None
        return sel[0]

    def _renomear(self):
        r = self._selecionado()
        if not r:
            return
        from tkinter import simpledialog
        novo = simpledialog.askstring("Renomear tipo", f"Novo nome para “{r}”\n(se já existir outro tipo com esse nome, os dois são juntados):",
                                      initialvalue=r, parent=self.winfo_toplevel())
        if novo and novo.strip() and novo.strip() != r:
            m = AP.Memoria()
            try:
                m.renomear_rotulo(r, novo)
            finally:
                m.fechar()
            self.atualizar()

    def _esquecer(self):
        r = self._selecionado()
        if r and messagebox.askyesno("Esquecer", f"Esquecer todos os exemplos de “{r}”?", parent=self.winfo_toplevel()):
            m = AP.Memoria()
            try:
                m.esquecer_rotulo(r)
            finally:
                m.fechar()
            self.atualizar()

    def _apagar_tudo(self):
        if messagebox.askyesno("Apagar tudo", "Apagar TODA a memória? (os PDFs não são mexidos; dá para treinar de novo)", parent=self.winfo_toplevel()):
            m = AP.Memoria()
            try:
                m.esquecer_tudo()
            finally:
                m.fechar()
            self.atualizar()

    def _exportar(self):
        destino = filedialog.asksaveasfilename(parent=self.winfo_toplevel(), defaultextension=".json", initialfile="memoria_central_pdf.json",
                                               filetypes=[("Memória do Central PDF", "*.json")])
        if destino:
            m = AP.Memoria()
            try:
                n = m.exportar(destino)
            finally:
                m.fechar()
            self._log(f"⤓ {n} exemplo(s) gravados em {destino} (leve este arquivo para outro PC e use “Importar”).")

    def _importar(self):
        arq = filedialog.askopenfilename(parent=self.winfo_toplevel(), filetypes=[("Memória do Central PDF", "*.json")])
        if arq:
            m = AP.Memoria()
            try:
                n = m.importar(arq)
            except Exception as e:
                messagebox.showerror("Importar", f"Não consegui importar:\n{e}", parent=self.winfo_toplevel())
                return
            finally:
                m.fechar()
            self._log(f"⤒ {n} exemplo(s) novos importados.")
            self.atualizar()

    def obter_config(self) -> dict:
        return {}
