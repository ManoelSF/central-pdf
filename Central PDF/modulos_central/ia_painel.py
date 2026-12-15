# -*- coding: utf-8 -*-
"""Aba "IA no programa": o que está instalado, onde a IA aparece em cada ferramenta e um atalho para usar cada uma.
Não faz nada sozinha: não baixa, não liga o modelo e não lê documentos; só abre as telas que já existem."""
import tkinter as tk
from tkinter import ttk

from modulos_central import busca_semantica as S
from modulos_central import ia_local as IA
from modulos_central.nucleo import AbaBase
from tema_central import FONTE, esc

COR_OK, COR_FALTA = "#15803d", "#b45309"
CONVERSA = "IA de conversa"
SIGNIFICADO = "Busca por significado"

# (chave, título, qual modelo usa, o que faz, exemplo, onde fica, texto do botão)
USOS = (
    ("regra", "Montar a regra de subpastas", CONVERSA,
     "Você descreve em português as subpastas que cada pessoa ou cliente deve ter e a IA monta a lista. Você confere, edita e só então usa.",
     "“Pasta de cliente com procuração e contrato, petições, provas, decisões e financeiro”",
     "Criar pastas  ▸  ✨ Regra com IA…", "Abrir o assistente"),
    ("mapa", "Montar o mapa de pastas da rede", CONVERSA,
     "Você explica como as pastas estão organizadas (ou cola a lista) e a IA monta o mapa que “Enviar para as pastas” segue.",
     "“Dentro de Clientes há uma pasta por cliente, e nela Processos, Contratos e Financeiro”",
     "Enviar para as pastas  ▸  🗂 Mapa de pastas  ▸  ✨ Montar com IA…", "Abrir o assistente"),
    ("tipo", "Segunda opinião sobre o tipo de um documento", CONVERSA,
     "Nos documentos que o programa não reconheceu, ou deixou para revisar, a IA lê o texto e sugere o tipo. A decisão continua sua.",
     "Útil no começo, quando o programa ainda aprendeu poucos exemplos.",
     "Classificar documentos  ▸  Analisar  ▸  🤖 Perguntar à IA", "Ir para Classificar"),
    ("significado", "Achar páginas pelo assunto", SIGNIFICADO,
     "Em vez da palavra escrita igual, você descreve o que procura e o programa acha as páginas que tratam disso, mesmo escritas de outro jeito.",
     "“contrato de aluguel com multa por rescisão” acha também “locação” e “quebra do contrato”",
     "Buscar texto ou nome  ▸  Índice de pastas  ▸  por significado", "Ir para a busca"),
)

SEM_INSTALAR = (
    ("aprender", "Classificar documentos aprende com você",
     "Mostre exemplos (ou uma pasta já organizada) e ele passa a sugerir o tipo e o emissor dos próximos. Cada correção o deixa mais certeiro.",
     "Ir para Treinar"),
    ("paleta", "Buscar uma ação descrevendo o que você quer",
     "No campo de busca do menu, ou com Ctrl+K, escreva do seu jeito (“diminuir o pdf para o tribunal”) e ele indica a ferramenta.",
     "Abrir a busca (Ctrl+K)"),
)


class AbaIA(AbaBase):
    """Painel dos usos de IA do programa (tudo local e opcional)."""

    def __init__(self, parent, config, app):
        super().__init__(parent)
        self.app = app
        self.botoes = {}                                  # chave → botão (também usado nos testes)
        c = self._conteudo
        self._texto(c, "Tudo aqui roda no seu computador. Depois de instalada, a IA funciona sem internet e nenhum documento sai do PC. "
                       "Ela só é usada quando você clica, e você sempre confere o resultado antes de valer.").pack(fill="x", padx=12, pady=(10, 6))

        inst = ttk.LabelFrame(c, text=" O que está instalado neste computador ")
        inst.pack(fill="x", padx=10, pady=6)
        inst.columnconfigure(0, weight=1)
        self.lbl_conversa = self._linha_modelo(inst, 0, CONVERSA, f"Monta regras e mapas de pastas e opina sobre documentos. Download único: {IA.DESCRICAO[1]}.",
                                               "inst_conversa", self._gerenciar_conversa)
        ttk.Separator(inst).grid(row=1, column=0, columnspan=2, sticky="ew", padx=10)
        self.lbl_significado = self._linha_modelo(inst, 2, SIGNIFICADO, "Pesquisa nos seus PDFs pelo assunto. Download único: a partir de 126 MB.",
                                                  "inst_significado", self._gerenciar_significado)

        usos = ttk.LabelFrame(c, text=" Onde a IA é usada ")
        usos.pack(fill="x", padx=10, pady=6)
        usos.columnconfigure(0, weight=1)
        for i, (chave, titulo, modelo, faz, exemplo, onde, rotulo) in enumerate(USOS):
            if i:
                ttk.Separator(usos).grid(row=2 * i - 1, column=0, columnspan=2, sticky="ew", padx=10)
            bloco = ttk.Frame(usos)
            bloco.grid(row=2 * i, column=0, sticky="ew", padx=10, pady=8)
            ttk.Label(bloco, text=titulo, font=(FONTE, 10, "bold")).pack(anchor="w")
            self._texto(bloco, faz).pack(fill="x", pady=(2, 0))
            self._texto(bloco, "Ex.: " + exemplo if exemplo.startswith("“") else exemplo, "Suave.TLabel").pack(fill="x")
            self._texto(bloco, f"Onde fica: {onde}   ·   usa: {modelo}", "Suave.TLabel").pack(fill="x", pady=(2, 0))
            self._botao(usos, chave, rotulo, lambda k=chave: self.abrir_uso(k)).grid(row=2 * i, column=1, sticky="e", padx=10)

        extra = ttk.LabelFrame(c, text=" Recursos espertos que não precisam baixar nada ")
        extra.pack(fill="x", padx=10, pady=(6, 12))
        extra.columnconfigure(0, weight=1)
        for i, (chave, titulo, faz, rotulo) in enumerate(SEM_INSTALAR):
            bloco = ttk.Frame(extra)
            bloco.grid(row=i, column=0, sticky="ew", padx=10, pady=8)
            ttk.Label(bloco, text=titulo, font=(FONTE, 10, "bold")).pack(anchor="w")
            self._texto(bloco, faz).pack(fill="x", pady=(2, 0))
            self._botao(extra, chave, rotulo, lambda k=chave: self.abrir_uso(k)).grid(row=i, column=1, sticky="e", padx=10)

        self.bind("<Map>", lambda e: self.atualizar(), add="+")          # volta sempre atualizado (instalou/removeu em outra tela)
        self.atualizar()

    # ── peças ────────────────────────────────────────────────────────────────
    def _texto(self, pai, texto, estilo="TLabel"):
        """Rótulo que quebra a linha conforme a largura que receber."""
        lbl = ttk.Label(pai, text=texto, style=estilo, justify="left", wraplength=esc(520))
        lbl.bind("<Configure>", lambda e: e.widget.configure(wraplength=max(esc(200), e.width - 4)))
        return lbl

    def _botao(self, pai, chave, rotulo, comando):
        b = ttk.Button(pai, text=rotulo, command=comando, width=22)
        self.botoes[chave] = b
        return b

    def _linha_modelo(self, pai, linha, nome, resumo, chave, comando):
        bloco = ttk.Frame(pai)
        bloco.grid(row=linha, column=0, sticky="ew", padx=10, pady=8)
        ttk.Label(bloco, text=nome, font=(FONTE, 10, "bold")).pack(anchor="w")
        self._texto(bloco, resumo, "Suave.TLabel").pack(fill="x")
        estado = self._texto(bloco, "")
        estado.pack(fill="x", pady=(2, 0))
        self._botao(pai, chave, "Instalar / gerenciar…", comando).grid(row=linha, column=1, sticky="e", padx=10)
        return estado

    # ── estado ───────────────────────────────────────────────────────────────
    def atualizar(self):
        if IA.instalada():
            self.lbl_conversa.config(text="✔ Instalada", foreground=COR_OK)
        else:
            self.lbl_conversa.config(text="Ainda não instalada", foreground=COR_FALTA)
        prontos = S.instalados()
        if prontos:
            self.lbl_significado.config(text="✔ Instalada: " + ", ".join(S.MODELOS[m]["nome"] for m in prontos), foreground=COR_OK)
        else:
            self.lbl_significado.config(text="Ainda não instalada", foreground=COR_FALTA)

    def _ao_fechar_janela(self, janela):
        def fechou(e):
            if str(e.widget) == str(janela):
                self.after(60, self.atualizar)
        janela.bind("<Destroy>", fechou, add="+")

    def _gerenciar_conversa(self):
        from modulos_central import ia_ui
        self._ao_fechar_janela(ia_ui.dialogo_instalar(self.winfo_toplevel()))

    def _indice(self):
        return self.app.aba11.partes[1][1]

    def _gerenciar_significado(self):
        from modulos_central import ia_ui
        self._ao_fechar_janela(ia_ui.dialogo_semantica(self.winfo_toplevel(), self._indice().var_modelo_sem))

    # ── ir para cada uso ─────────────────────────────────────────────────────
    def abrir_uso(self, chave):
        app = self.app
        if chave == "regra":
            app.mostrar("aba40")
            app.after(150, app.aba40._regra_com_ia)
        elif chave == "mapa":
            app.mostrar("aba5")
            app.after(150, lambda: app.aba5.abrir_mapa(com_ia=True))
        elif chave == "tipo":
            app._abrir_alvo("aba70", 0)
        elif chave == "significado":
            app._abrir_alvo("aba11", 1)
            indice = self._indice()
            indice.var_modo.set("significado")
            indice._atualizar_modo()
        elif chave == "aprender":
            app._abrir_alvo("aba70", 1)
        elif chave == "paleta":
            app.abrir_paleta()

    def obter_config(self) -> dict:
        return {}
