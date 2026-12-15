# -*- coding: utf-8 -*-
"""DIGITALIZAÇÃO (Fase 2): separar por folha com QR, limpar scans, pasta vigiada — e RENOMEAR PELO TÍTULO do PDF."""
import os
import shutil
import threading
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import fitz

from modulos_central import pdf_lote as L
from modulos_central.nucleo import AbaBase, resolver_origem
from modulos_central.protocolo import AbaPDFLote


class _AbaLoteSimples(AbaPDFLote):
    """Como AbaPDFLote, mas sem o campo 'sufixo' (a saída tem outra regra de nome)."""
    ROTULO_SAIDA = "Pasta de saída:"
    SUFIXO_PADRAO = ""

    def _bloco_arquivos(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Arquivos ")
        frm.pack(fill="x", **self.pad)
        self._criar_linha_selecao(frm, "Pasta com os PDFs:", self.var_entrada, 0, unico=True)
        self._criar_linha_selecao(frm, self.ROTULO_SAIDA, self.var_saida, 1)
        ttk.Label(frm, text="📄 = processar um arquivo só.  O original NUNCA é apagado nem alterado (a menos que a opção diga o contrário).",
                  style="Suave.TLabel").grid(row=2, column=1, sticky="w", padx=10, pady=(0, 6))
        return frm

    def _destino(self):
        pasta, _ = resolver_origem(self.var_entrada.get())
        return self.var_saida.get().strip() or os.path.join(pasta, self.SUBPASTA_PADRAO)

    SUBPASTA_PADRAO = "Resultado"


# ══════════════════════════════════════════════════════════════════════════════
#  1) SEPARAR POR FOLHA SEPARADORA (QR)
# ══════════════════════════════════════════════════════════════════════════════
class AbaSepararQR(_AbaLoteSimples):
    TEXTO_BOTAO = "Separar os PDFs"
    SUBPASTA_PADRAO = "Separados"
    ROTULO_SAIDA = "Pasta de saída (vazia = subpasta “Separados”):"

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_descartar = tk.BooleanVar(value=config.get("descartar", True))
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" Como funciona ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, justify="left", wraplength=780, text=(
            "1) Clique em “Gerar folhas separadoras”, imprima e coloque uma folha ANTES de cada documento da pilha.\n"
            "2) Digitalize a pilha toda num PDF só.   3) Escolha esse PDF aqui e clique em “Separar”: o programa corta em cada folha separadora "
            "e descarta a folha.\nSe você preencheu nome e tipo ao gerar a folha, cada parte já sai como “Nome - TIPO.pdf”.")).grid(
            row=0, column=0, columnspan=2, sticky="w", **self.pad)
        ttk.Checkbutton(frm, text="Descartar as folhas separadoras (não entram nos PDFs novos)", variable=self.var_descartar).grid(
            row=1, column=0, sticky="w", **self.pad)
        ttk.Button(frm, text="🖨 Gerar folhas separadoras…", command=self._dialogo_folhas).grid(row=1, column=1, sticky="e", **self.pad)
        frm.columnconfigure(0, weight=1)
        gerar, ler = L.qr_disponivel()
        if not (gerar and ler):
            falta = ([] if gerar else ["segno"]) + ([] if ler else ["opencv-python-headless"])
            ttk.Label(frm, foreground="#b45309", text="⚠ Falta instalar: pip install " + " ".join(falta) +
                      "   (rode Instalar_Dependencias.bat de novo).").grid(row=2, column=0, columnspan=2, sticky="w", **self.pad)
        self._botao_e_log()

    def obter_config(self) -> dict:
        d = self._config_base()
        d["descartar"] = self.var_descartar.get()
        return d

    def _preparar(self, nomes):
        if not L.qr_disponivel()[1]:
            self._log("❌ Falta a biblioteca para ler QR code: pip install opencv-python-headless")
            return False
        return True

    def _tratar(self, caminho, nome):
        ger = L.separar_por_folha(caminho, self._destino(), self.var_descartar.get(), self._log, self._cancelado)
        self._log(f"   ✓ {len(ger)} documento(s)")

    def _pasta_destino_atual(self):
        return self._destino()

    def _dialogo_folhas(self):
        if not L.qr_disponivel()[0]:
            messagebox.showinfo("Folhas separadoras", "Falta a biblioteca para gerar QR code:\n\npip install segno\n\n(rode o Instalar_Dependencias.bat de novo).")
            return
        win = tk.Toplevel(self.winfo_toplevel())
        win.title("Gerar folhas separadoras")
        win.transient(self.winfo_toplevel())
        f = ttk.Frame(win, padding=16)
        f.pack(fill="both", expand=True)
        v_nome, v_tipo, v_cop = tk.StringVar(), tk.StringVar(), tk.IntVar(value=5)
        ttk.Label(f, text="Gerar folhas separadoras", font=("Segoe UI", 13, "bold")).grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(f, text="Nome e tipo são opcionais: se preencher, cada documento já sai com esse nome.", style="Suave.TLabel").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(0, 8))
        ttk.Label(f, text="Nome (opcional):").grid(row=2, column=0, sticky="w", pady=3)
        ttk.Entry(f, textvariable=v_nome, width=36).grid(row=2, column=1, sticky="ew", pady=3)
        ttk.Label(f, text="Tipo (opcional):").grid(row=3, column=0, sticky="w", pady=3)
        ttk.Entry(f, textvariable=v_tipo, width=36).grid(row=3, column=1, sticky="ew", pady=3)
        ttk.Label(f, text="Quantas folhas:").grid(row=4, column=0, sticky="w", pady=3)
        ttk.Spinbox(f, from_=1, to=500, textvariable=v_cop, width=8).grid(row=4, column=1, sticky="w", pady=3)

        def gerar():
            destino = filedialog.asksaveasfilename(parent=win, defaultextension=".pdf", initialfile="folhas_separadoras.pdf",
                                                   filetypes=[("PDF", "*.pdf")])
            if not destino:
                return
            try:
                L.gerar_folha_separadora(destino, v_nome.get(), v_tipo.get(), int(v_cop.get()))
            except Exception as e:
                messagebox.showerror("Folhas separadoras", f"Não consegui gerar:\n{e}", parent=win)
                return
            win.destroy()
            if messagebox.askyesno("Folhas separadoras", f"Gerado:\n{destino}\n\nAbrir para imprimir?"):
                try:
                    os.startfile(destino)
                except Exception:
                    pass
        b = ttk.Frame(f)
        b.grid(row=5, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(b, text="Cancelar", command=win.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(b, text="Gerar PDF", style="Accent.TButton", command=gerar).pack(side="right")
        f.columnconfigure(1, weight=1)
        win.grab_set()


# ══════════════════════════════════════════════════════════════════════════════
#  2) LIMPAR DIGITALIZAÇÕES
# ══════════════════════════════════════════════════════════════════════════════
class AbaLimparScans(AbaPDFLote):
    SUFIXO_PADRAO = "_limpo"
    TEXTO_BOTAO = "Limpar digitalização"

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_brancas = tk.BooleanVar(value=config.get("brancas", True))
        self.var_bordas = tk.BooleanVar(value=config.get("bordas", True))
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" O que limpar nas páginas digitalizadas ")
        frm.pack(fill="x", **self.pad)
        ttk.Checkbutton(frm, text="Remover páginas em branco (verso vazio de folha impressa só na frente)", variable=self.var_brancas).grid(
            row=0, column=0, sticky="w", **self.pad)
        ttk.Checkbutton(frm, text="Cortar a borda escura / sombra do scanner (a página fica só com o papel; nada é apagado do arquivo)",
                        variable=self.var_bordas).grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Label(frm, text="Só mexe em páginas que são imagem digitalizada; páginas digitais (com texto) ficam como estão. "
                            "Para endireitar páginas tortas use “Preparar para protocolo › Endireitar”.", style="Suave.TLabel",
                  wraplength=780, justify="left").grid(row=2, column=0, sticky="w", padx=10, pady=(0, 6))
        self._botao_e_log()

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"brancas": self.var_brancas.get(), "bordas": self.var_bordas.get()})
        return d

    def _preparar(self, nomes):
        if not (self.var_brancas.get() or self.var_bordas.get()):
            self._log("⚠️ Marque pelo menos uma opção.")
            return False
        return True

    def _tratar(self, caminho, nome):
        with fitz.open(caminho) as doc:
            n0 = len(doc)
            rel = L.limpar_digitalizacao(doc, self.var_brancas.get(), self.var_bordas.get())
            saida = self._caminho_saida(nome)
            doc.save(saida, garbage=4, deflate=True)
            n1 = len(doc)
        partes = []
        if rel["brancas"]:
            partes.append(f"{len(rel['brancas'])} página(s) em branco removida(s) (" + ", ".join(map(str, rel["brancas"][:12])) + ("…" if len(rel["brancas"]) > 12 else "") + ")")
        if rel["cortadas"]:
            partes.append(f"borda cortada em {rel['cortadas']} página(s)")
        self._log("   ✓ " + ("; ".join(partes) if partes else "nada a limpar") + f"  ({n0} → {n1} págs.)  →  {os.path.basename(saida)}")


# ══════════════════════════════════════════════════════════════════════════════
#  3) PASTA VIGIADA
# ══════════════════════════════════════════════════════════════════════════════
class AbaPastaVigiada(AbaBase):
    ACOES = ["Aplicar uma receita (Automatizar em lote)", "Separar por folha separadora (QR)", "Limpar digitalização (brancas e bordas)"]

    def __init__(self, parent, config, receitas_fn=None):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        self._receitas_fn = receitas_fn or (lambda: [])
        self.var_entrada = tk.StringVar(value=config.get("entrada", ""))
        self.var_saida = tk.StringVar(value=config.get("saida", ""))
        self.var_acao = tk.StringVar(value=config.get("acao", self.ACOES[0]))
        self.var_receita = tk.StringVar(value=config.get("receita", ""))
        self.var_intervalo = tk.IntVar(value=config.get("intervalo", 5))
        self.var_ja_existentes = tk.BooleanVar(value=config.get("ja_existentes", True))
        self._parar = threading.Event()
        self._thread = None
        self._contagem = {"ok": 0, "erro": 0}
        self._criar_layout()

    def _criar_layout(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Pasta vigiada ")
        frm.pack(fill="x", **self.pad)
        self._criar_linha_selecao(frm, "Pasta do scanner (onde chegam os PDFs):", self.var_entrada, 0)
        self._criar_linha_selecao(frm, "Pasta dos resultados (vazia = “Resultados”):", self.var_saida, 1)
        ttk.Label(frm, text="O programa olha a pasta a cada poucos segundos. Cada PDF novo é tratado e o ORIGINAL vai para a subpasta “Processados” "
                            "(ou “Com erro”), então nada é apagado nem tratado duas vezes.", style="Suave.TLabel", wraplength=780, justify="left").grid(
            row=2, column=0, columnspan=3, sticky="w", padx=10, pady=(0, 6))
        acao = ttk.LabelFrame(self._conteudo, text=" O que fazer com cada PDF novo ")
        acao.pack(fill="x", **self.pad)
        ttk.Label(acao, text="Ação:").grid(row=0, column=0, sticky="w", **self.pad)
        cb = ttk.Combobox(acao, textvariable=self.var_acao, values=self.ACOES, state="readonly", width=48)
        cb.grid(row=0, column=1, sticky="w", **self.pad)
        ttk.Label(acao, text="Receita:").grid(row=1, column=0, sticky="w", **self.pad)
        self.cb_receita = ttk.Combobox(acao, textvariable=self.var_receita, state="readonly", width=48, postcommand=self._carregar_receitas)
        self.cb_receita.grid(row=1, column=1, sticky="w", **self.pad)
        ttk.Label(acao, text="(só para “Aplicar uma receita”: as receitas vêm da ferramenta Automatizar em lote)", style="Suave.TLabel").grid(
            row=1, column=2, sticky="w", **self.pad)
        ttk.Label(acao, text="Olhar a pasta a cada (segundos):").grid(row=2, column=0, sticky="w", **self.pad)
        ttk.Spinbox(acao, from_=2, to=120, textvariable=self.var_intervalo, width=6).grid(row=2, column=1, sticky="w", **self.pad)
        ttk.Checkbutton(acao, text="Tratar também os PDFs que já estão na pasta quando eu iniciar", variable=self.var_ja_existentes).grid(
            row=3, column=0, columnspan=3, sticky="w", **self.pad)
        barra = ttk.Frame(self._conteudo)
        barra.pack(pady=8)
        self.btn_executar = ttk.Button(barra, text="▶ Iniciar vigilância", command=self._alternar)
        self.btn_executar.pack(side="left")
        self.lbl_estado = ttk.Label(barra, text="   parada", style="Suave.TLabel")
        self.lbl_estado.pack(side="left")
        self._criar_area_log(height=12)
        self._carregar_receitas()

    def _carregar_receitas(self):
        nomes = [r.get("nome", "") for r in self._receitas_fn()]
        self.cb_receita["values"] = nomes
        if nomes and self.var_receita.get() not in nomes:
            self.var_receita.set(nomes[0])

    def obter_config(self) -> dict:
        return {"entrada": self.var_entrada.get(), "saida": self.var_saida.get(), "acao": self.var_acao.get(),
                "receita": self.var_receita.get(), "intervalo": self.var_intervalo.get(), "ja_existentes": self.var_ja_existentes.get()}

    def _pasta_destino_atual(self):
        return self.var_saida.get().strip() or os.path.join(self.var_entrada.get().strip(), "Resultados")

    # ── controle ──
    def _alternar(self):
        if self._thread and self._thread.is_alive():
            self._parar.set()
            self.btn_executar.config(text="▶ Iniciar vigilância")
            self.lbl_estado.config(text="   parando…")
            return
        entrada = self.var_entrada.get().strip()
        if not os.path.isdir(entrada):
            messagebox.showinfo("Pasta vigiada", "Escolha a pasta do scanner (ela precisa existir).")
            return
        if self.var_acao.get() == self.ACOES[0]:
            receita = next((r for r in self._receitas_fn() if r.get("nome") == self.var_receita.get()), None)
            if not receita or not receita.get("passos"):
                messagebox.showinfo("Pasta vigiada", "Escolha uma receita com passos (monte uma em “Automatizar em lote”).")
                return
        elif self.var_acao.get() == self.ACOES[1] and not L.qr_disponivel()[1]:
            messagebox.showinfo("Pasta vigiada", "Falta a biblioteca para ler QR code:\n\npip install opencv-python-headless")
            return
        self._parar.clear()
        self._contagem = {"ok": 0, "erro": 0}
        self._thread = threading.Thread(target=self._loop, daemon=True)
        self._thread.start()
        self.btn_executar.config(text="⏹ Parar vigilância")
        self._atualizar_estado()

    def _atualizar_estado(self):
        try:
            if self._thread and self._thread.is_alive():
                self.lbl_estado.config(text=f"   👁 vigiando…  {self._contagem['ok']} tratado(s), {self._contagem['erro']} com erro")
                self.after(1000, self._atualizar_estado)
            else:
                self.lbl_estado.config(text=f"   parada  ({self._contagem['ok']} tratado(s), {self._contagem['erro']} com erro)")
                self.btn_executar.config(text="▶ Iniciar vigilância")
        except tk.TclError:
            pass

    # ── a vigilância em si (roda em thread) ──
    def _loop(self):
        entrada = self.var_entrada.get().strip()
        saida = self._pasta_destino_atual()
        acao = self.var_acao.get()
        receita = next((r for r in self._receitas_fn() if r.get("nome") == self.var_receita.get()), None)
        try:
            intervalo = max(2, int(self.var_intervalo.get()))
        except Exception:
            intervalo = 5
        self._log(f"👁 Vigiando: {entrada}")
        self._log(f"   ação: {acao}" + (f" — {receita['nome']}" if acao == self.ACOES[0] and receita else ""))
        vistos = {}
        if not self.var_ja_existentes.get():
            for f in self._pdfs(entrada):
                vistos[f] = (None, None, -1)              # marca os que já estavam: ficam de fora
        tentativas = {}
        while not self._parar.is_set():
            try:
                for f in self._pdfs(entrada):
                    if self._parar.is_set():
                        break
                    cam = os.path.join(entrada, f)
                    try:
                        st = os.stat(cam)
                    except OSError:
                        continue
                    ant = vistos.get(f)
                    if ant and ant[2] == -1:
                        continue
                    sig = (st.st_size, st.st_mtime)
                    if ant and ant[:2] == sig:
                        estaveis = ant[2] + 1
                    else:
                        estaveis = 0
                    vistos[f] = (sig[0], sig[1], estaveis)
                    if estaveis >= 1 and st.st_size > 0:             # igual em duas olhadas seguidas = terminou de chegar
                        if self._tratar_arquivo(entrada, saida, f, acao, receita, tentativas):
                            vistos.pop(f, None)
                vistos = {k: v for k, v in vistos.items() if os.path.exists(os.path.join(entrada, k))}
            except Exception as e:
                self._log(f"❌ Erro ao olhar a pasta: {e}")
            self._parar.wait(intervalo)
        self._log("⏹ Vigilância parada.")

    @staticmethod
    def _pdfs(pasta):
        try:
            return sorted(f for f in os.listdir(pasta) if f.lower().endswith(".pdf") and os.path.isfile(os.path.join(pasta, f)))
        except OSError:
            return []

    def _mover(self, cam, subpasta):
        destino = os.path.join(os.path.dirname(cam), subpasta)
        os.makedirs(destino, exist_ok=True)
        os.replace(cam, L.caminho_livre(os.path.join(destino, os.path.basename(cam))))

    def _tratar_arquivo(self, entrada, saida, nome, acao, receita, tentativas) -> bool:
        """True quando o arquivo saiu da pasta (tratado ou mandado para 'Com erro'); False para tentar de novo depois."""
        cam = os.path.join(entrada, nome)
        try:
            with open(cam, "rb"):
                pass
        except OSError:
            return False                                     # ainda em uso (scanner gravando)
        self._log(f"📄 {nome}")
        try:
            if acao == self.ACOES[0]:
                from modulos_central import receitas_motor as RM
                gerados = RM.processar_arquivo(receita["passos"], cam, saida, receita.get("sufixo", "_editado"), log=lambda m: self._log("   " + str(m).strip()))
                self._log(f"   ✓ {len(gerados)} arquivo(s) em {saida}")
            elif acao == self.ACOES[1]:
                L.separar_por_folha(cam, saida, True, self._log)
            else:
                os.makedirs(saida, exist_ok=True)
                with fitz.open(cam) as doc:
                    rel = L.limpar_digitalizacao(doc)
                    destino = L.caminho_livre(os.path.join(saida, os.path.splitext(nome)[0] + "_limpo.pdf"))
                    doc.save(destino, garbage=4, deflate=True)
                self._log(f"   ✓ {len(rel['brancas'])} em branco removida(s), borda cortada em {rel['cortadas']}  →  {os.path.basename(destino)}")
            self._mover(cam, "Processados")
            self._contagem["ok"] += 1
            return True
        except PermissionError:
            tentativas[nome] = tentativas.get(nome, 0) + 1
            if tentativas[nome] < 6:
                return False
            self._log("   ⚠ o arquivo continua em uso; desisti dele (vai para “Com erro”).")
        except Exception as e:
            self._log(f"   ❌ {e}")
        try:
            self._mover(cam, "Com erro")
        except OSError:
            pass
        self._contagem["erro"] += 1
        return True


# ══════════════════════════════════════════════════════════════════════════════
#  4) RENOMEAR PELO TÍTULO DO PDF
# ══════════════════════════════════════════════════════════════════════════════
class AbaRenomearTitulo(AbaPDFLote):
    SUFIXO_PADRAO = ""
    TEXTO_BOTAO = "Renomear pelo título"
    MODOS = ["Renomear no lugar (dá para desfazer)", "Copiar com o novo nome (o original não muda)"]

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_modo = tk.StringVar(value=config.get("modo", self.MODOS[0]))
        self.var_pref = tk.StringVar(value=config.get("prefixo", ""))
        self.var_suf = tk.StringVar(value=config.get("sufixo_nome", ""))
        self.var_meta = tk.BooleanVar(value=config.get("metadados", True))
        self._simular = False
        self._criar_layout()

    def _bloco_arquivos(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Arquivos ")
        frm.pack(fill="x", **self.pad)
        self._criar_linha_selecao(frm, "Pasta com os PDFs:", self.var_entrada, 0, unico=True)
        self._criar_linha_selecao(frm, "Pasta de saída (só no modo “copiar”):", self.var_saida, 1)
        return frm

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" Como dar o nome ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, text="Para PDFs digitais (com texto): o nome vira o título do documento, achado no cabeçalho da 1ª página "
                            "(o maior texto) ou nas propriedades do PDF.", style="Suave.TLabel", wraplength=780, justify="left").grid(
            row=0, column=0, columnspan=3, sticky="w", padx=10, pady=(4, 2))
        ttk.Label(frm, text="O que fazer:").grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Combobox(frm, textvariable=self.var_modo, values=self.MODOS, state="readonly", width=44).grid(row=1, column=1, sticky="w", **self.pad)
        ttk.Label(frm, text="Acrescentar no começo:").grid(row=2, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_pref, width=24).grid(row=2, column=1, sticky="w", **self.pad)
        ttk.Label(frm, text="Acrescentar no fim:").grid(row=3, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_suf, width=24).grid(row=3, column=1, sticky="w", **self.pad)
        ttk.Checkbutton(frm, text="Usar o título das propriedades do PDF quando ele for confiável", variable=self.var_meta).grid(
            row=4, column=0, columnspan=3, sticky="w", **self.pad)
        ttk.Label(frm, text="PDFs escaneados (sem texto) não têm título para ler: eles são pulados (use “Pelo conteúdo (OCR)”).", style="Suave.TLabel").grid(
            row=5, column=0, columnspan=3, sticky="w", padx=10, pady=(0, 6))
        ttk.Button(self._conteudo, text="👁 Simular (só mostrar como ficaria)", command=self._simulando).pack(pady=(6, 0))
        self._botao_e_log()

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"modo": self.var_modo.get(), "prefixo": self.var_pref.get(), "sufixo_nome": self.var_suf.get(), "metadados": self.var_meta.get()})
        return d

    def _simulando(self):
        self._simular = True
        self._iniciar_thread()

    def _processar(self):
        try:
            super()._processar()
        finally:
            self._simular = False

    def _tratar(self, caminho, nome):
        with fitz.open(caminho) as doc:
            titulo = L.titulo_do_pdf(doc, self.var_meta.get())
        if not titulo:
            self._log("   ⏭ sem título legível (pulado)")
            return
        novo = L.nome_seguro(f"{self.var_pref.get()}{titulo}{self.var_suf.get()}") + ".pdf"
        pasta = os.path.dirname(caminho)
        if novo.lower() == nome.lower():
            self._log("   = já tem esse nome")
            return
        no_lugar = self.var_modo.get() == self.MODOS[0]
        base_dest = pasta if no_lugar else (self.var_saida.get().strip() or pasta)
        destino = L.caminho_livre(os.path.join(base_dest, novo))
        if self._simular:
            self._log(f"   (simulação) → {os.path.basename(destino)}")
            return
        os.makedirs(base_dest, exist_ok=True)
        if no_lugar:
            os.rename(caminho, destino)
        else:
            shutil.copy2(caminho, destino)
        self._log(f"   ✓ → {os.path.basename(destino)}")
