# -*- coding: utf-8 -*-
"""blindar_ui.py — tela “Blindar” (sub-aba de Preparar para protocolo): PDF só de imagens, cifrado e fechado contra alteração.
A lógica está em blindar.py."""
import tkinter as tk
from tkinter import messagebox, ttk

from modulos_central import blindar as B
from modulos_central.protocolo import AbaPDFLote

CORES = ("Manter as cores", "Tons de cinza (arquivo bem menor)")


class AbaBlindar(AbaPDFLote):
    SUFIXO_PADRAO = "_blindado"
    TEXTO_BOTAO = "Blindar (gravar cópia só de imagens)"

    def __init__(self, parent, config):
        super().__init__(parent, config)
        nivel = config.get("nivel", B.NIVEL_PADRAO)
        self.var_nivel = tk.StringVar(value=nivel if nivel in B.NIVEIS else B.NIVEL_PADRAO)
        cor = config.get("cores", CORES[0])
        self.var_cores = tk.StringVar(value=cor if cor in CORES else CORES[0])
        self.var_marca = tk.StringVar(value=config.get("marca", ""))
        self.var_imprimir = tk.BooleanVar(value=config.get("imprimir", False))
        # as senhas NUNCA são guardadas: nem na configuração, nem no log
        self.var_dono = tk.StringVar()
        self.var_abrir = tk.StringVar()
        self.var_original = tk.StringVar()
        self.var_mostrar = tk.BooleanVar(value=False)
        self._senha_criada = ""
        self._dono_usado = ""
        self._criar_layout()

    def _criar_layout(self):
        self._bloco_arquivos()
        frm = ttk.LabelFrame(self._conteudo, text=" Como blindar ")
        frm.pack(fill="x", **self.pad)
        frm.columnconfigure(1, weight=1)
        ttk.Label(frm, text="Qualidade das imagens:").grid(row=0, column=0, sticky="w", **self.pad)
        f = ttk.Frame(frm)
        f.grid(row=0, column=1, sticky="w")
        ttk.Combobox(f, textvariable=self.var_nivel, values=list(B.NIVEIS), state="readonly", width=28).pack(side="left", padx=10)
        ttk.Combobox(f, textvariable=self.var_cores, values=list(CORES), state="readonly", width=32).pack(side="left", padx=4)
        ttk.Label(frm, text="Marca d’água (opcional):").grid(row=1, column=0, sticky="w", **self.pad)
        f = ttk.Frame(frm)
        f.grid(row=1, column=1, sticky="ew")
        ttk.Entry(f, textvariable=self.var_marca, width=44).pack(side="left", padx=10)
        ttk.Label(f, text="Ex.: CÓPIA CONFERIDA. Fica gravada nos pixels.", style="Suave.TLabel").pack(side="left")

        senhas = ttk.LabelFrame(self._conteudo, text=" Senhas (não ficam guardadas em lugar nenhum) ")
        senhas.pack(fill="x", **self.pad)
        senhas.columnconfigure(1, weight=1)
        ttk.Label(senhas, text="Senha de edição (dono):").grid(row=0, column=0, sticky="w", **self.pad)
        f = ttk.Frame(senhas)
        f.grid(row=0, column=1, sticky="w")
        self.ent_dono = ttk.Entry(f, textvariable=self.var_dono, show="•", width=28)
        self.ent_dono.pack(side="left", padx=10)
        ttk.Button(f, text="Gerar senha forte", style="Barra.TButton", command=self._gerar).pack(side="left")
        ttk.Label(f, text="  Vazia = o programa cria uma e mostra no fim.", style="Suave.TLabel").pack(side="left")
        ttk.Label(senhas, text="Senha para abrir (opcional):").grid(row=1, column=0, sticky="w", **self.pad)
        self.ent_abrir = ttk.Entry(senhas, textvariable=self.var_abrir, show="•", width=28)
        self.ent_abrir.grid(row=1, column=1, sticky="w", padx=10, pady=5)
        ttk.Label(senhas, text="Senha do PDF original (se tiver):").grid(row=2, column=0, sticky="w", **self.pad)
        self.ent_original = ttk.Entry(senhas, textvariable=self.var_original, show="•", width=28)
        self.ent_original.grid(row=2, column=1, sticky="w", padx=10, pady=5)
        ttk.Checkbutton(senhas, text="Mostrar as senhas", variable=self.var_mostrar, command=self._alternar_senhas).grid(
            row=3, column=0, columnspan=2, sticky="w", **self.pad)

        ttk.Checkbutton(self._conteudo, text="Permitir imprimir (desligado = nem imprimir; ligado, a pessoa ainda pode “imprimir em PDF”)",
                        variable=self.var_imprimir).pack(anchor="w", padx=14, pady=(2, 0))
        ttk.Label(self._conteudo, style="Suave.TLabel", wraplength=900, justify="left", text=(
            "O resultado é um PDF só de imagens: não há texto para selecionar nem para editar, e nada de formulário, comentário, anexo, "
            "marcador ou metadado. O arquivo é cifrado (AES-256) e TODAS as permissões de alteração ficam desligadas. É uma cópia nova: "
            "o original não é alterado. O programa reabre o resultado e confere tudo antes de dizer “pronto”.\n"
            "Dificulta muito, mas não impede: quem tiver tempo pode refazer o texto por OCR. Dividir e reduzir o tamanho deve ser feito "
            "ANTES de blindar (essas ferramentas gravam sem as restrições). Guarde o original: a cópia blindada não tem texto pesquisável."
        )).pack(anchor="w", padx=14, pady=(4, 0))
        self._botao_e_log()

    def _alternar_senhas(self):
        marca = "" if self.var_mostrar.get() else "•"
        for e in (self.ent_dono, self.ent_abrir, self.ent_original):
            e.configure(show=marca)

    def _gerar(self):
        senha = B.senha_forte()
        self.var_dono.set(senha)
        self.var_mostrar.set(True)
        self._alternar_senhas()
        try:
            self.clipboard_clear()
            self.clipboard_append(senha)
        except tk.TclError:
            pass
        self._set_status("Senha de edição gerada e copiada para a área de transferência.")

    def obter_config(self) -> dict:
        d = self._config_base()
        d.update({"nivel": self.var_nivel.get(), "cores": self.var_cores.get(), "marca": self.var_marca.get().strip(),
                  "imprimir": self.var_imprimir.get()})
        return d

    # ── execução ─────────────────────────────────────────────────────────────
    def _preparar(self, nomes) -> bool:
        dono, abrir = self.var_dono.get().strip(), self.var_abrir.get().strip()
        if dono and abrir and dono == abrir:
            self._log("❌ A senha de edição precisa ser DIFERENTE da senha para abrir.")
            return False
        self._senha_criada = ""
        if not dono:
            self._senha_criada = B.senha_forte()                # uma só para todos os arquivos desta execução
            self._log("ℹ Sem senha de edição informada: o programa criou uma (será mostrada no fim; não vai para o log).")
        self._dono_usado = dono or self._senha_criada
        return True

    def _tratar(self, caminho, nome):
        dpi, qualidade = B.NIVEIS[self.var_nivel.get()]
        destino = self._caminho_saida(nome)
        res = B.blindar_pdf(
            caminho, destino, dpi=dpi, qualidade=qualidade, cinza=self.var_cores.get() == CORES[1], senha_dono=self._dono_usado,
            senha_abrir=self.var_abrir.get().strip(), permitir_imprimir=self.var_imprimir.get(), marca=self.var_marca.get().strip(),
            senha_original=self.var_original.get(),
            progresso=lambda i, n: self._set_status(f"{nome}: página {i}/{n}"), cancelado=self._cancelado)
        mb = lambda b: f"{b / 1048576:.1f} MB" if b >= 1048576 else f"{b / 1024:.0f} KB"
        self._log(f"   ✓ {res['paginas']} página(s) → {destino.split(chr(92))[-1]}   ({mb(res['bytes_antes'])} → {mb(res['bytes_depois'])})")
        for linha in res["conferido"]:
            self._log(f"     ✔ conferido: {linha}")
        if res["reduzidas"]:
            self._log(f"     ℹ páginas muito grandes tiveram a resolução reduzida: {res['reduzidas'][:8]}")
        self._log(f"     SHA-256: {res['sha256']}  (para provar depois que o arquivo enviado não foi alterado)")

    def _processar(self):
        self._senha_criada = ""
        try:
            super()._processar()
        finally:
            senha = self._senha_criada
            self._senha_criada = ""
            self._dono_usado = ""
            if senha:
                def _mostrar():
                    try:
                        self.clipboard_clear()
                        self.clipboard_append(senha)
                    except tk.TclError:
                        pass
                    messagebox.showinfo(
                        "Senha de edição criada",
                        f"A senha de edição criada para os arquivos blindados é:\n\n{senha}\n\n"
                        "Ela já foi copiada para a área de transferência. Anote-a se quiser mudar as permissões depois: "
                        "o programa não a guarda em lugar nenhum.", parent=self.winfo_toplevel())
                self.after(0, _mostrar)
