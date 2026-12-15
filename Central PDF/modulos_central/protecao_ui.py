# -*- coding: utf-8 -*-
"""
protecao_ui.py — a ferramenta "Bloquear arquivos" (menu: Editar e preparar), com duas sub-abas:
  • Bloquear     coloca senha para ABRIR e/ou bloqueia a EDIÇÃO de PDF, Word (.docx) e Excel (.xlsx);
  • Desbloquear  tira os bloqueios de quem sabe a senha.
Sempre grava uma CÓPIA (o original não muda) e aceita "Desfazer". As senhas só existem na tela e na memória durante o trabalho:
não vão para configuração, log nem arquivo temporário. A lógica está em protecao.py.
"""
import os
import shutil
import tempfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from modulos_central import protecao as P
from modulos_central.analise_ui import _tabela
from modulos_central.nucleo import AbaBase, esc

FILTROS = [("PDF, Word e Excel", "*.pdf *.docx *.doc *.xlsx *.xls"), ("PDF", "*.pdf"), ("Word", "*.docx *.doc"), ("Excel", "*.xlsx *.xls")]


class _AbaProtecao(AbaBase):
    """Base das duas sub-abas: lista de arquivos + onde gravar + botão + andamento."""
    EXTS_ACEITAS = (".pdf", ".docx", ".xlsx", ".doc", ".xls")
    MULTI_ARQUIVOS = True
    SUFIXO_PADRAO = "_bloqueado"
    TEXTO_BOTAO = "Executar"

    def __init__(self, parent, config):
        super().__init__(parent)
        self.arquivos = []
        self.var_saida = tk.StringVar(value=config.get("saida", ""))
        self.var_sufixo = tk.StringVar(value=config.get("sufixo", self.SUFIXO_PADRAO))
        self.var_mostrar = tk.BooleanVar(value=False)
        self._campos_senha = []
        self._dados = {}

    # ── lista de arquivos ────────────────────────────────────────────────────
    def _bloco_lista(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Arquivos (PDF, Word .docx e Excel .xlsx) ")
        frm.pack(fill="x", **self.pad)
        fr, self.tv = _tabela(frm, [("arq", "Arquivo"), ("pasta", "Pasta"), ("tipo", "Tipo"), ("sit", "Situação hoje")], [230, 300, 60, 240], altura=6)
        fr.pack(fill="x", padx=10, pady=(6, 4))
        bt = ttk.Frame(frm)
        bt.pack(anchor="w", padx=10, pady=(0, 6))
        ttk.Button(bt, text="➕ Adicionar arquivos…", command=self._escolher_arquivos).pack(side="left", padx=(0, 6))
        ttk.Button(bt, text="📁 Adicionar pasta…", command=self._escolher_pasta).pack(side="left", padx=(0, 6))
        ttk.Button(bt, text="Remover selecionados", command=self._remover).pack(side="left", padx=(0, 6))
        ttk.Button(bt, text="Limpar a lista", command=self._limpar_lista).pack(side="left")
        self.lbl_lista = ttk.Label(frm, text="Dica: arraste os arquivos (ou uma pasta) para a janela.", style="Suave.TLabel")
        self.lbl_lista.pack(anchor="w", padx=10, pady=(0, 6))

    def _bloco_saida(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Onde gravar ")
        frm.pack(fill="x", **self.pad)
        frm.columnconfigure(1, weight=1)
        self._criar_linha_selecao(frm, "Pasta de saída (vazia = ao lado de cada original):", self.var_saida, 0)
        ttk.Label(frm, text="Acrescentar ao nome:").grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_sufixo, width=18).grid(row=1, column=1, sticky="w", padx=10, pady=5)
        ttk.Label(frm, text="Ex.: contrato.docx → contrato" + self.SUFIXO_PADRAO + ".docx.  O original NÃO é alterado e nada é sobrescrito.",
                  style="Suave.TLabel", wraplength=esc(700), justify="left").grid(row=2, column=1, sticky="w", padx=10, pady=(0, 6))

    def _bloco_botao(self):
        self.btn_executar = ttk.Button(self._conteudo, text=self.TEXTO_BOTAO, command=self._executar)
        self.btn_executar.pack(pady=8)
        self._criar_area_log(height=10)

    def _campo_senha(self, pai, var, **grade):
        e = ttk.Entry(pai, textvariable=var, show="•", width=26)
        e.grid(**grade)
        self._campos_senha.append(e)
        return e

    def _alternar_mostrar(self):
        for e in self._campos_senha:
            e.configure(show="" if self.var_mostrar.get() else "•")

    # ── arquivos ─────────────────────────────────────────────────────────────
    def adicionar(self, caminhos):
        """Soma arquivos (e o que houver de PDF/Word/Excel dentro das pastas). Devolve quantos entraram."""
        novos = []
        for c in caminhos:
            if os.path.isdir(c):
                for raiz, _d, nomes in os.walk(c):
                    novos.extend(os.path.join(raiz, n) for n in sorted(nomes, key=str.lower))
            else:
                novos.append(c)
        n = 0
        for c in novos:
            c = os.path.normpath(c)
            if P.tipo_do_arquivo(c) is None or c in self.arquivos or os.path.basename(c).startswith("~$"):
                continue
            self.arquivos.append(c)
            est = P.estado(c)
            self.tv.insert("", "end", iid=c, values=(os.path.basename(c), os.path.dirname(c), P.ROTULO_TIPO[est["tipo"]], P.resumo_estado(est)))
            n += 1
        self.lbl_lista.config(text=f"{len(self.arquivos)} arquivo(s) na lista." if self.arquivos else
                              "Dica: arraste os arquivos (ou uma pasta) para a janela.")
        return n

    def _escolher_arquivos(self):
        arqs = filedialog.askopenfilenames(parent=self.winfo_toplevel(), filetypes=FILTROS)
        if arqs:
            self.adicionar(list(arqs))

    def _escolher_pasta(self):
        p = filedialog.askdirectory(parent=self.winfo_toplevel())
        if p:
            n = self.adicionar([p])
            if not n:
                messagebox.showinfo("Adicionar pasta", "Não achei PDF, Word (.docx) ou Excel (.xlsx) novos nessa pasta.", parent=self.winfo_toplevel())

    def _remover(self):
        for iid in self.tv.selection():
            self.tv.delete(iid)
            if iid in self.arquivos:
                self.arquivos.remove(iid)
        self.lbl_lista.config(text=f"{len(self.arquivos)} arquivo(s) na lista." if self.arquivos else "A lista está vazia.")

    def _limpar_lista(self):
        self.tv.delete(*self.tv.get_children())
        self.arquivos.clear()
        self.lbl_lista.config(text="A lista está vazia.")

    def aceita_arquivos(self):
        return True

    def receber_arquivos(self, caminhos):
        n = self.adicionar(list(caminhos))
        if not n:
            raise ValueError("Nada novo para adicionar: use PDF, Word (.docx) ou Excel (.xlsx) que ainda não estejam na lista.")
        return f"{n} arquivo(s) na lista de “{self.NOME_TELA}”."

    NOME_TELA = "Bloquear arquivos"

    def _pasta_destino_atual(self):
        saida = self.var_saida.get().strip()
        if saida:
            return saida
        return os.path.dirname(self.arquivos[0]) if self.arquivos else ""

    def _saida_de(self, caminho, sufixo):
        pasta = self._dados.get("saida") or os.path.dirname(caminho)
        base = os.path.splitext(os.path.basename(caminho))[0]
        return P.caminho_livre(pasta, base, sufixo, P.extensao_de_saida(caminho))          # .doc → .docx, .xls → .xlsx

    def _gravar_copia(self, origem, destino, funcao):
        """Faz o trabalho numa pasta temporária e só então move para o destino (assim o Desfazer enxerga o arquivo novo)."""
        tmp = tempfile.mkdtemp(prefix="cpdf_copia_")
        try:
            provisorio = os.path.join(tmp, os.path.basename(destino))
            resultado = funcao(origem, provisorio)
            shutil.move(provisorio, destino)
            return resultado
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    # ── execução ─────────────────────────────────────────────────────────────
    def _validar(self):
        """Gancho (thread principal): confere a tela e devolve o que o trabalho precisa (ou None)."""
        raise NotImplementedError

    def _executar(self):
        if self._executando:
            return
        dados = self._validar()
        if dados is None:
            return
        dados["saida"] = self.var_saida.get().strip()
        dados["sufixo"] = self.var_sufixo.get().strip()
        self._dados = dados
        self._iniciar_thread()

    def _tratar(self, caminho):
        raise NotImplementedError

    def _processar(self):
        self.btn_executar.config(state="disabled")
        ok = pulados = falhas = 0
        try:
            lista = list(self.arquivos)
            for i, c in enumerate(lista, 1):
                if self._cancelado():
                    self._log("⏹ Cancelado.")
                    break
                self._set_status(f"Arquivo {i}/{len(lista)}")
                self._log(f"📄 {os.path.basename(c)}")
                if not os.path.isfile(c):
                    self._log("   ❌ o arquivo não existe mais.")
                    falhas += 1
                    continue
                try:
                    r = self._tratar(c)
                    if r == "pulou":
                        pulados += 1
                    else:
                        ok += 1
                except P.ErroProtecao as e:
                    falhas += 1
                    self._log(f"   ❌ {e}")
                except Exception as e:
                    falhas += 1
                    self._log(f"   ❌ erro inesperado: {e}")
            self._log(f"\n✨ Concluído — {ok} arquivo(s) feito(s)" + (f", {pulados} pulado(s)" if pulados else "") + (f", {falhas} com problema." if falhas else "."))
        finally:
            self._dados = {}                 # as senhas saem da memória deste objeto
            self.btn_executar.config(state="normal")

    def obter_config(self) -> dict:
        return {"saida": self.var_saida.get(), "sufixo": self.var_sufixo.get()}       # NUNCA as senhas


# ══════════════════════════════════════════════════════════════════════════════
class AbaBloquear(_AbaProtecao):
    SUFIXO_PADRAO = "_bloqueado"
    TEXTO_BOTAO = "🔒 Bloquear os arquivos (grava cópias)"

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_abrir = tk.BooleanVar(value=config.get("abrir", True))
        self.var_edicao = tk.BooleanVar(value=config.get("edicao", False))
        self.var_senha_abrir, self.var_senha_abrir2, self.var_senha_edicao = (tk.StringVar() for _ in range(3))
        self.var_perm = {k: tk.BooleanVar(value=config.get("perm_" + k, k == "imprimir")) for k in P.PERMISSOES_PDF}
        self.var_modo_word = tk.StringVar(value=config.get("modo_word", "restricao"))
        self.var_marca = tk.BooleanVar(value=config.get("marca", False))
        self.var_marca_img = tk.StringVar(value=config.get("marca_imagem", ""))
        self.var_marca_forca = tk.StringVar(value=str(config.get("marca_forca", P.INTENSIDADE_PADRAO)))
        modelo = config.get("marca_modelo", "grade")
        self.var_marca_modelo = tk.StringVar(value=P.MODELOS_MARCA.get(modelo, P.MODELOS_MARCA["grade"]))     # na tela: o nome do modelo
        self._previa_agendada = None
        self._previa_img = None
        self._criar_layout()
        for var in (self.var_marca_img, self.var_marca_forca, self.var_marca_modelo):
            var.trace_add("write", lambda *a: self._agendar_previa())
        self._agendar_previa()

    def _criar_layout(self):
        self._bloco_lista()
        frm = ttk.LabelFrame(self._conteudo, text=" O que bloquear ")
        frm.pack(fill="x", **self.pad)
        frm.columnconfigure(3, weight=1)
        ttk.Checkbutton(frm, text="Senha para ABRIR o arquivo (sem ela ninguém lê)", variable=self.var_abrir).grid(
            row=0, column=0, columnspan=4, sticky="w", **self.pad)
        ttk.Label(frm, text="Senha:").grid(row=1, column=0, sticky="e", padx=(30, 4), pady=2)
        self._campo_senha(frm, self.var_senha_abrir, row=1, column=1, sticky="w", pady=2)
        ttk.Label(frm, text="Repita a senha:").grid(row=1, column=2, sticky="e", padx=(14, 4), pady=2)
        self._campo_senha(frm, self.var_senha_abrir2, row=1, column=3, sticky="w", pady=2)
        ttk.Checkbutton(frm, text="BLOQUEAR A EDIÇÃO (o arquivo abre, mas não dá para alterar)", variable=self.var_edicao).grid(
            row=2, column=0, columnspan=4, sticky="w", padx=10, pady=(10, 2))
        ttk.Label(frm, text="Senha de edição:").grid(row=3, column=0, sticky="e", padx=(30, 4), pady=2)
        self._campo_senha(frm, self.var_senha_edicao, row=3, column=1, sticky="w", pady=2)
        ttk.Label(frm, text="É ela que depois libera a edição (no Word, até 15 caracteres: o Word ignora o resto). Se também usar senha para abrir, "
                            "em PDF a senha de edição tem de ser diferente.",
                  style="Suave.TLabel", wraplength=esc(520), justify="left").grid(row=3, column=2, columnspan=2, sticky="w", padx=(14, 0))
        ttk.Label(frm, text="No Word:").grid(row=4, column=0, sticky="e", padx=(30, 4), pady=(8, 2))
        w = ttk.Frame(frm)
        w.grid(row=4, column=1, columnspan=3, sticky="w", pady=(8, 2))
        ttk.Radiobutton(w, text="Travar o documento (recomendado)", value="restricao", variable=self.var_modo_word).pack(side="left", padx=(0, 14))
        ttk.Radiobutton(w, text="Só perguntar a senha ao abrir (deixa salvar cópia e editar)", value="gravacao", variable=self.var_modo_word).pack(side="left")
        ttk.Label(frm, text="Em PDF continuam liberados:").grid(row=5, column=0, columnspan=2, sticky="e", padx=(30, 4), pady=(6, 2))
        f = ttk.Frame(frm)
        f.grid(row=5, column=2, columnspan=2, sticky="w", pady=(6, 2))
        for chave, rotulo in (("imprimir", "imprimir"), ("copiar", "copiar o texto"), ("editar", "editar o PDF"), ("anotar", "anotar e preencher formulários")):
            ttk.Checkbutton(f, text=rotulo, variable=self.var_perm[chave]).pack(side="left", padx=(0, 10))
        ttk.Label(frm, style="Suave.TLabel", wraplength=esc(780), justify="left", text=(
            "Word, “travar o documento”: abre, mas não deixa digitar, e as cópias salvas continuam travadas; só a senha de edição libera. "
            "No Excel as planilhas e a estrutura ficam protegidas. "
            "Bloquear a edição é uma barreira, não um cofre: para um PDF que a pessoa só possa VER, use Preparar para protocolo › Blindar.")).grid(
            row=6, column=0, columnspan=4, sticky="w", padx=10, pady=(2, 2))
        self.lbl_office = ttk.Label(frm, style="Suave.TLabel", text=self._texto_office(), wraplength=esc(780), justify="left")
        self.lbl_office.grid(row=7, column=0, columnspan=4, sticky="w", padx=10, pady=(0, 2))
        linha = ttk.Frame(frm)
        linha.grid(row=8, column=0, columnspan=4, sticky="w", padx=10, pady=(2, 8))
        ttk.Checkbutton(linha, text="Mostrar as senhas", variable=self.var_mostrar, command=self._alternar_mostrar).pack(side="left")
        ttk.Label(linha, text="   ⚠ Anote as senhas num lugar seguro: sem elas não há como recuperar o arquivo.", foreground=self._cor_aviso()).pack(side="left")
        self._bloco_marca()
        self._bloco_saida()
        self._bloco_botao()

    def _bloco_marca(self):
        frm = ttk.LabelFrame(self._conteudo, text=" Marca d'água do escritório (opcional) ")
        frm.pack(fill="x", **self.pad)
        frm.columnconfigure(1, weight=1)
        ttk.Checkbutton(frm, text="Colocar a marca d'água em cada página (pode ser usada mesmo sem senha)", variable=self.var_marca).grid(
            row=0, column=0, columnspan=3, sticky="w", **self.pad)
        ttk.Label(frm, text="Imagem do logo:").grid(row=1, column=0, sticky="w", **self.pad)
        ttk.Entry(frm, textvariable=self.var_marca_img).grid(row=1, column=1, sticky="ew", padx=10, pady=5)
        ttk.Button(frm, text="Escolher imagem…", command=self._escolher_marca).grid(row=1, column=2, padx=(0, 10), pady=5)
        ttk.Label(frm, text="Modelo:").grid(row=2, column=0, sticky="w", **self.pad)
        ttk.Combobox(frm, textvariable=self.var_marca_modelo, values=list(P.MODELOS_MARCA.values()), state="readonly", width=34).grid(
            row=2, column=1, sticky="w", padx=10, pady=5)
        ttk.Label(frm, text="Intensidade (%):").grid(row=3, column=0, sticky="w", **self.pad)
        ttk.Spinbox(frm, from_=5, to=60, increment=1, width=6, textvariable=self.var_marca_forca).grid(row=3, column=1, sticky="w", padx=10, pady=5)
        self.lbl_previa = tk.Label(frm, text="escolha o logo\npara ver como fica", bd=1, relief="solid", bg="white", fg="#666666")
        self.lbl_previa.grid(row=0, column=3, rowspan=5, sticky="n", padx=(6, 12), pady=8)
        ttk.Label(frm, style="Suave.TLabel", wraplength=esc(600), justify="left", text=(
            "A imagem escolhida fica lembrada neste computador. Fundo branco vira transparente. O modelo vale para todas as páginas no PDF e no Word; "
            "no Excel vai no cabeçalho (aparece na visualização de página e na impressão).")).grid(
            row=4, column=0, columnspan=3, sticky="nw", padx=10, pady=(0, 8))

    def _modelo_escolhido(self):
        nome = self.var_marca_modelo.get()
        return next((chave for chave, rotulo in P.MODELOS_MARCA.items() if rotulo == nome), "grade")

    def _forca(self):
        try:
            forca = int(float(self.var_marca_forca.get().replace(",", ".")))
        except ValueError:
            forca = P.INTENSIDADE_PADRAO
        return max(3, min(100, forca))

    def _agendar_previa(self):
        if self._previa_agendada:
            self.after_cancel(self._previa_agendada)
        self._previa_agendada = self.after(250, self._mostrar_previa)

    def _mostrar_previa(self):
        """Desenha a miniatura da página com o modelo e a intensidade escolhidos."""
        self._previa_agendada = None
        imagem = self.var_marca_img.get().strip().strip('"')
        try:
            if not os.path.isfile(imagem):
                raise ValueError("sem logo")
            from PIL import ImageTk
            self._previa_img = ImageTk.PhotoImage(P.previa_marca(imagem, self._forca(), self._modelo_escolhido(), esc(150)), master=self)
            self.lbl_previa.configure(image=self._previa_img, text="")
        except Exception:
            self._previa_img = None
            self.lbl_previa.configure(image="", text="escolha o logo\npara ver como fica")

    def _escolher_marca(self):
        arq = filedialog.askopenfilename(parent=self.winfo_toplevel(), title="Logo do escritório",
                                         filetypes=[("Imagens", "*.png *.jpg *.jpeg *.bmp *.gif *.tif *.tiff *.webp")])
        if arq:
            self.var_marca_img.set(os.path.normpath(arq))
            self.var_marca.set(True)

    @staticmethod
    def _cor_aviso():
        from tema_central import COR_AVISO
        return COR_AVISO

    @staticmethod
    def _texto_office():
        def estado(tipo):
            try:
                return "instalado ✓" if P.office_disponivel(tipo) else "NÃO instalado"
            except Exception:
                return "não consegui verificar"
        return (f"Word: {estado('docx')}  ·  Excel: {estado('xlsx')}.  Em Word e Excel, a senha para abrir (e a edição do Word) usam o próprio "
                "programa instalado; o PDF e a proteção das planilhas do Excel funcionam sem nada disso.")

    def _validar(self):
        if not self.arquivos:
            messagebox.showinfo("Bloquear", "Adicione pelo menos um arquivo.", parent=self.winfo_toplevel())
            return None
        abrir, edicao = self.var_abrir.get(), self.var_edicao.get()
        marca = None
        if self.var_marca.get():
            imagem = self.var_marca_img.get().strip().strip('"')
            if not os.path.isfile(imagem):
                messagebox.showinfo("Bloquear", "Escolha a imagem do logo para a marca d'água.", parent=self.winfo_toplevel())
                return None
            marca = (imagem, self._forca(), self._modelo_escolhido())
        if not abrir and not edicao and not marca:
            messagebox.showinfo("Bloquear", "Marque o que fazer: senha para abrir, bloqueio da edição ou marca d'água.", parent=self.winfo_toplevel())
            return None
        s_abrir, s_edicao = self.var_senha_abrir.get(), self.var_senha_edicao.get()
        if abrir:
            if not s_abrir:
                messagebox.showinfo("Bloquear", "Digite a senha para abrir.", parent=self.winfo_toplevel())
                return None
            if s_abrir != self.var_senha_abrir2.get():
                messagebox.showwarning("Bloquear", "As duas senhas para abrir não são iguais. Digite de novo.", parent=self.winfo_toplevel())
                return None
        if edicao and not s_edicao:
            messagebox.showinfo("Bloquear", "Digite a senha de edição.", parent=self.winfo_toplevel())
            return None
        tipos = {P.tipo_do_arquivo(a) for a in self.arquivos}
        if abrir and edicao and "pdf" in tipos and s_abrir == s_edicao:
            messagebox.showwarning("Bloquear", "Para PDF, a senha de edição precisa ser DIFERENTE da senha para abrir "
                                   "(com a mesma, quem abre o PDF passa a poder tudo).", parent=self.winfo_toplevel())
            return None
        if edicao and "docx" in tipos and len(s_edicao) > P.LIMITE_SENHA_EDICAO_WORD:
            messagebox.showwarning("Bloquear", f"Para arquivos Word, a senha de edição pode ter no máximo {P.LIMITE_SENHA_EDICAO_WORD} caracteres: o Word "
                                   "ignora o que passar disso (quem souber só os primeiros caracteres consegue liberar).\n\n"
                                   "Use uma senha de edição mais curta (ou tire o Word da lista).", parent=self.winfo_toplevel())
            return None
        falta = []
        if "docx" in tipos and not P.office_disponivel("docx"):
            falta.append("Word")
        if "xlsx" in tipos and (abrir or marca or any(P.eh_legado(a) for a in self.arquivos)) and not P.office_disponivel("xlsx"):
            falta.append("Excel")
        if falta:
            if not messagebox.askyesno("Bloquear", "O Microsoft " + " e o ".join(falta) + " não está instalado neste computador, então "
                                       "os arquivos desse tipo serão pulados (os PDFs são bloqueados normalmente).\n\nContinuar?", parent=self.winfo_toplevel()):
                return None
        pergunta = (f"Gravar {len(self.arquivos)} cópia(s) bloqueada(s)?\n\nGuarde as senhas: não há como recuperar o conteúdo sem elas."
                    if abrir or edicao else f"Gravar {len(self.arquivos)} cópia(s) com a marca d'água (sem senha)?")
        if not messagebox.askyesno("Bloquear", pergunta, parent=self.winfo_toplevel()):
            return None
        return {"abrir": s_abrir if abrir else "", "edicao": s_edicao if edicao else "",
                "permitir": tuple(k for k, v in self.var_perm.items() if v.get()), "marca": marca, "modo_word": self.var_modo_word.get()}

    def _tratar(self, caminho):
        d = self._dados
        tipo = P.tipo_do_arquivo(caminho)
        est = P.estado(caminho)
        if est["abrir"] or est["edicao"]:
            self._log(f"   ⚠ já está bloqueado ({P.resumo_estado(est)}): pulei. Use “Desbloquear” primeiro.")
            return "pulou"
        if tipo == "docx" and not P.office_disponivel("docx"):
            self._log("   ⚠ sem o Microsoft Word neste computador: pulei.")
            return "pulou"
        legado = P.eh_legado(caminho)
        if tipo == "xlsx" and (d["abrir"] or d["marca"] or legado) and not P.office_disponivel("xlsx"):
            self._log("   ⚠ sem o Microsoft Excel neste computador: pulei.")
            return "pulou"
        destino = self._saida_de(caminho, d["sufixo"])
        if tipo == "docx" or (tipo == "xlsx" and (legado or d["abrir"] or d["marca"])):
            self._log("   ⏳ usando o " + ("Word" if tipo == "docx" else "Excel") + " (pode levar alguns segundos)…")
        if legado:
            self._log(f"   ℹ formato antigo: será gravado como {P.extensao_de_saida(caminho)} (mais seguro).")
        self._gravar_copia(caminho, destino, lambda o, p: P.bloquear(o, p, d["abrir"], d["edicao"], d["permitir"], d["marca"], d["modo_word"]))
        edicao_txt = ("senha para modificar" if tipo == "docx" and d["modo_word"] == "gravacao" else "edição bloqueada") if d["edicao"] else ""
        quais = " + ".join(x for x in (("senha para abrir" if d["abrir"] else ""), edicao_txt, ("marca d'água" if d["marca"] else "")) if x)
        self._log(f"   ✓ {os.path.basename(destino)}  ({quais})")
        return "ok"

    def obter_config(self) -> dict:
        cfg = super().obter_config()
        cfg.update({"abrir": self.var_abrir.get(), "edicao": self.var_edicao.get(), "modo_word": self.var_modo_word.get(),
                    "marca": self.var_marca.get(), "marca_imagem": self.var_marca_img.get(), "marca_forca": self.var_marca_forca.get(),
                    "marca_modelo": self._modelo_escolhido()})
        cfg.update({"perm_" + k: v.get() for k, v in self.var_perm.items()})
        return cfg


# ══════════════════════════════════════════════════════════════════════════════
class AbaDesbloquear(_AbaProtecao):
    SUFIXO_PADRAO = "_desbloqueado"
    TEXTO_BOTAO = "🔓 Desbloquear os arquivos (grava cópias)"
    NOME_TELA = "Bloquear arquivos › Desbloquear"

    def __init__(self, parent, config):
        super().__init__(parent, config)
        self.var_senha_abrir, self.var_senha_edicao = tk.StringVar(), tk.StringVar()
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_lista()
        frm = ttk.LabelFrame(self._conteudo, text=" As senhas que você sabe ")
        frm.pack(fill="x", **self.pad)
        ttk.Label(frm, text="Senha para abrir:").grid(row=0, column=0, sticky="e", padx=(10, 4), pady=4)
        self._campo_senha(frm, self.var_senha_abrir, row=0, column=1, sticky="w", pady=4)
        ttk.Label(frm, text="Senha de edição:").grid(row=0, column=2, sticky="e", padx=(14, 4), pady=4)
        self._campo_senha(frm, self.var_senha_edicao, row=0, column=3, sticky="w", pady=4)
        ttk.Label(frm, style="Suave.TLabel", wraplength=esc(780), justify="left", text=(
            "Preencha só as que o arquivo tiver (a coluna “Situação hoje” mostra). Para PDF, a senha para abrir só abre; para tirar as "
            "restrições (copiar, imprimir, editar) é preciso a senha de edição. Arquivo bloqueado sem senha (restrição simples) "
            "pode ser liberado deixando os campos vazios. Senha errada: o arquivo é recusado e nada é gravado.")).grid(
            row=1, column=0, columnspan=4, sticky="w", padx=10, pady=(0, 4))
        ttk.Checkbutton(frm, text="Mostrar as senhas", variable=self.var_mostrar, command=self._alternar_mostrar).grid(
            row=2, column=0, columnspan=4, sticky="w", padx=10, pady=(0, 6))
        self._bloco_saida()
        self._bloco_botao()

    def _validar(self):
        if not self.arquivos:
            messagebox.showinfo("Desbloquear", "Adicione pelo menos um arquivo.", parent=self.winfo_toplevel())
            return None
        return {"abrir": self.var_senha_abrir.get(), "edicao": self.var_senha_edicao.get()}

    def _tratar(self, caminho):
        d = self._dados
        est = P.estado(caminho)
        legado = P.eh_legado(caminho)
        if not legado and not est["abrir"] and not est["edicao"]:
            self._log("   ℹ não tem bloqueio: pulei.")
            return "pulou"
        tipo = P.tipo_do_arquivo(caminho)
        if tipo in ("docx", "xlsx") and (legado or est["abrir"] or tipo == "docx") and not P.office_disponivel(tipo):
            self._log("   ⚠ para isso é preciso o Microsoft " + ("Word" if tipo == "docx" else "Excel") + " neste computador: pulei.")
            return "pulou"
        destino = self._saida_de(caminho, d["sufixo"] or "_desbloqueado")
        if tipo in ("docx", "xlsx") and (legado or est["abrir"] or tipo == "docx"):
            self._log("   ⏳ usando o " + ("Word" if tipo == "docx" else "Excel") + " (pode levar alguns segundos)…")
        r = self._gravar_copia(caminho, destino, lambda o, p: P.desbloquear(o, p, d["abrir"], d["edicao"]))
        self._log(f"   ✓ {os.path.basename(destino)}  ({r})")
        return "ok"
