# -*- coding: utf-8 -*-
"""
visual_central.py — peças do visual: ícones de linha, controles arredondados (ttk) e itens do menu lateral.

Não precisa de biblioteca além do Pillow, que o programa já usa. Os ícones são máscaras PNG em  icones\\fluent\\
(Fluent UI System Icons, Microsoft, licença MIT — ver LICENCA.txt lá) e recebem a cor do visual na hora, então
valem para qualquer um dos visuais, em qualquer zoom e também no Tk 8.6. Se um ícone faltar, quem chamou continua
usando o emoji/texto de antes.

Cores: o dicionário `P` é a paleta do tema (tema_central.PALETAS[...]); tamanhos em pixels passam por `esc` (zoom).
"""
import os
import tkinter as tk

from PIL import Image, ImageDraw, ImageTk

PASTA_ICONES = os.path.join(os.path.dirname(os.path.abspath(__file__)), "icones", "fluent")
PASTA_PROPRIOS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "icones", "proprios")      # desenhados para este programa


def _arquivo_do_icone(nome):
    for pasta in (PASTA_ICONES, PASTA_PROPRIOS):
        c = os.path.join(pasta, nome + ".png")
        if os.path.isfile(c):
            return c
    return os.path.join(PASTA_ICONES, nome + ".png")


# chave da ferramenta no menu → ícone
ICONES_MENU = {
    "aba80": "cadeado",
    "aba8": "document_edit", "aba2": "merge", "aba24": "building_government", "aba15": "eye_off", "aba60": "form",
    "aba62": "branch_compare", "aba56": "scan", "aba31": "flash", "aba23": "arrow_sync", "aba11": "search",
    "aba3": "rename", "aba70": "brain_circuit", "aba20": "text_bullet_list", "aba40": "folder_add", "aba5": "folder_arrow_right",
    "aba90": "brilhos",
}


def mistura(a: str, b: str, t: float) -> str:
    """Cor entre a e b (t=0 → a, t=1 → b), em #rrggbb."""
    ca = [int(a[i:i + 2], 16) for i in (1, 3, 5)]
    cb = [int(b[i:i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{round(x + (y - x) * t):02x}" for x, y in zip(ca, cb))


def cor_escura(c: str) -> bool:
    r, g, b = (int(c[i:i + 2], 16) for i in (1, 3, 5))
    return 0.299 * r + 0.587 * g + 0.114 * b < 128


def _guardados(widget) -> dict:
    """Imagens já criadas neste interpretador Tk (também mantém a referência viva, senão a imagem some)."""
    raiz = widget._root()
    d = getattr(raiz, "_visual_imagens", None)
    if d is None:
        d = raiz._visual_imagens = {}
    return d


def icone(widget, nome: str, cor: str, lado: int):
    """Ícone `nome` na cor `cor`, com `lado` pixels. None se o arquivo não existir."""
    chave = ("icone", nome, cor, lado)
    d = _guardados(widget)
    if chave not in d:
        try:
            mascara = Image.open(_arquivo_do_icone(nome)).convert("L").resize((lado, lado), Image.LANCZOS)
        except (OSError, ValueError):
            d[chave] = None
        else:
            im = Image.new("RGBA", (lado, lado), cor)
            im.putalpha(mascara)
            d[chave] = ImageTk.PhotoImage(im, master=widget._root())
    return d[chave]


def com_icone(botao, nome: str, cor: str, lado: int, cor_desligado: str = None):
    """Põe o ícone à esquerda do texto de um botão ttk; com `cor_desligado`, o ícone acompanha o estado desabilitado."""
    img = icone(botao, nome, cor, lado)
    if img is None:
        return botao
    if cor_desligado:
        apagado = icone(botao, nome, cor_desligado, lado)
        botao.configure(image=(str(img), "disabled", str(apagado)), compound="left")
    else:
        botao.configure(image=img, compound="left")
    return botao


def caixa(widget, larg: int, alt: int, raio: int, cor: str, fora: str, borda: str = None, esp: int = 1, baixo: tuple = None):
    """Retângulo de cantos arredondados (desenhado 4× maior e reduzido, para a borda ficar lisa), com `fora` em volta.
    `baixo`=(cor, altura, margem) desenha um traço na parte de baixo (aba selecionada)."""
    chave = ("caixa", larg, alt, raio, cor, fora, borda, esp, baixo)
    d = _guardados(widget)
    if chave not in d:
        k = 4
        im = Image.new("RGB", (larg * k, alt * k), fora)
        p = ImageDraw.Draw(im)
        p.rounded_rectangle((0, 0, larg * k - 1, alt * k - 1), radius=raio * k, fill=cor, outline=borda, width=esp * k if borda else 0)
        if baixo:
            c, a, m = baixo
            p.rectangle((m * k, (alt - a) * k, (larg - m) * k - 1, alt * k - 1), fill=c)   # reto: o meio se repete
        d[chave] = ImageTk.PhotoImage(im.resize((larg, alt), Image.LANCZOS), master=widget._root())
    return d[chave]


def _marca(widget, lado: int, vao: int, redonda: bool, estado: str, P: dict, forte: str, fundo_marca: str, contorno: str):
    """Desenho da caixa de marcar / botão de opção. estado: 'nao', 'sim' ou 'meio' (indefinido)."""
    chave = ("marca", lado, vao, redonda, estado, forte, fundo_marca, contorno, P["fundo"])
    d = _guardados(widget)
    if chave not in d:
        k = 4
        L = lado * k
        im = Image.new("RGB", ((lado + vao) * k, L), P["fundo"])
        p = ImageDraw.Draw(im)
        cheio = estado != "nao"
        args = dict(fill=forte if cheio else fundo_marca, outline=None if cheio else contorno, width=0 if cheio else max(1, round(lado / 14)) * k)
        if redonda:
            p.ellipse((0, 0, L - 1, L - 1), **args)
        else:
            p.rounded_rectangle((0, 0, L - 1, L - 1), radius=L // 4, **args)
        claro = P["acento_txt"]
        if estado == "sim" and redonda:
            p.ellipse((L * .30, L * .30, L * .70, L * .70), fill=claro)
        elif estado == "sim":
            p.line([(L * .23, L * .52), (L * .42, L * .70), (L * .77, L * .32)], fill=claro, width=max(2, round(lado / 8)) * k, joint="curve")
        elif estado == "meio":
            p.rounded_rectangle((L * .24, L * .43, L * .76, L * .57), radius=L * .07, fill=claro)
        d[chave] = ImageTk.PhotoImage(im.resize((lado + vao, lado), Image.LANCZOS), master=widget._root())
    return d[chave]


def _seta(widget, lado: int, cor: str, antes: int, depois: int):
    """Setinha para baixo (listas), com folga transparente dos lados."""
    chave = ("seta", lado, cor, antes, depois)
    d = _guardados(widget)
    if chave not in d:
        try:
            mascara = Image.open(os.path.join(PASTA_ICONES, "chevron_down.png")).convert("L").resize((lado, lado), Image.LANCZOS)
        except OSError:
            mascara = Image.new("L", (lado, lado), 0)
            ImageDraw.Draw(mascara).polygon([(lado * .2, lado * .35), (lado * .8, lado * .35), (lado * .5, lado * .7)], fill=255)
        figura = Image.new("RGBA", (lado, lado), cor)
        figura.putalpha(mascara)
        im = Image.new("RGBA", (antes + lado + depois, lado), (0, 0, 0, 0))
        im.paste(figura, (antes, 0))
        d[chave] = ImageTk.PhotoImage(im, master=widget._root())
    return d[chave]


# botões que se repetem nas telas: texto antigo (com emoji) → (ícone, texto novo)
TROCAS = {
    "📜 Logs": ("document_text", "Logs"), "🧹 Limpar": ("broom", "Limpar"), "↩ Desfazer": ("arrow_undo", "Desfazer"),
    "📂 Abrir Pasta de Destino": ("open", "Abrir Pasta de Destino"), "⏹ Cancelar": ("dismiss_circle", "Cancelar"),
    "📄": ("document_add", ""), "...": ("folder_open", ""), "…": ("folder_open", ""),
}


def trocar_emojis(onde, P, esc):
    """Percorre os botões ttk dentro de `onde` e troca o emoji pelo ícone de linha (o que não tiver ícone fica igual)."""
    pilha = [onde]
    while pilha:
        w = pilha.pop()
        pilha.extend(w.winfo_children())
        if w.winfo_class() != "TButton":
            continue
        achado = TROCAS.get(str(w.cget("text")).strip())
        if not achado:
            continue
        nome, texto = achado
        nome_estilo = str(w.cget("style"))
        cor = P["perigo_txt"] if nome_estilo.startswith("Perigo") else (P["acento_txt"] if nome_estilo.startswith("Accent") else P["texto"])
        img = icone(w, nome, cor, esc(16))
        if img is None:
            continue
        apagado = icone(w, nome, P["botao_off_txt"], esc(16))
        w.configure(image=(str(img), "disabled", str(apagado)), compound="left" if texto else "image",
                    text=(" " + texto) if texto else "")
        if texto:
            w.configure(width=0)          # sem a largura mínima de 11 letras: com o ícone a fileira não caberia no zoom alto


def preparar_fontes(raiz, fonte: str):
    """O Tk escolhe a fonte dos símbolos (⬇ ⟲ ⧉…) conforme o que já desenhou antes. Sem um 'aquecimento', alguns caíam na
    Cambria Negrito, que não os tem (viravam um quadradinho). Desenhar um emoji e um símbolo primeiro resolve. Os rótulos
    ficam escondidos e vivos, para o Tk não descartar o que aprendeu sobre cada fonte."""
    if getattr(raiz, "_visual_fontes", None):
        return
    pesos = [(fonte, 8), (fonte, 9), (fonte, 10), (fonte, 11), (fonte, 9, "bold"), (fonte, 10, "bold"), (fonte, 14, "bold"),
             (fonte, 17, "bold"), (fonte, 8, "italic"), (fonte, 9, "italic"), "TkDefaultFont", "TkTextFont", "TkMenuFont"]
    raiz._visual_fontes = [tk.Label(raiz, font=f, text="\U0001F4C4⮌") for f in pesos]
    for rotulo in raiz._visual_fontes:
        rotulo.winfo_reqwidth()


# ─────────────────────────────────────────────────────────────────────────────
#  Controles ttk
# ─────────────────────────────────────────────────────────────────────────────
def aplicar_controles(raiz, estilo, P: dict, esc, fonte: str):
    """Troca o desenho dos controles ttk (botões, campos, listas, marcas, quadros, abas e barras de rolagem).
    Chamar depois dos estilos de cores; as cores de texto continuam vindo de lá."""
    preparar_fontes(raiz, fonte)
    pg, ct, borda, acento = P["fundo"], P["cartao"], P["borda"], P["acento"]
    borda_leve = mistura(borda, pg, .30)
    raio = max(3, esc(6))
    lado = 2 * raio + max(4, esc(4))
    margem = raio + 1
    criar = "cp.botao" not in estilo.element_names()             # os elementos só podem ser criados uma vez por interpretador

    # ATENÇÃO: o Tk preenche o meio do controle REPETINDO o miolo da imagem. Miolo pequeno (2×2) em controle grande são
    # centenas de milhares de desenhos por redesenho (a tela parece travada). Por isso as imagens têm miolo grande, e o
    # tamanho mínimo do controle é informado à parte (width/height).
    cheio_l, cheio_a = 2 * margem + max(64, esc(96)), 2 * margem + max(24, esc(32))

    def cx(cor, contorno=None, esp=1, fora=pg):
        return caixa(raiz, cheio_l, cheio_a, raio, cor, fora, contorno, esp)

    def elemento(nome, normal, estados=(), border=margem, padding=0, minimo=(lado, lado)):
        if criar:
            estilo.element_create(nome, "image", normal, *estados, border=border, padding=padding, sticky="nswe",
                                  width=minimo[0], height=minimo[1])

    grosso = max(2, esc(2))
    passando, apertado = mistura(ct, acento, .09), mistura(ct, acento, .18)
    desligado = cx(pg, borda_leve)
    elemento("cp.botao", cx(ct, borda), (("disabled", desligado), ("pressed", cx(apertado, acento)),
                                         ("active", cx(passando, mistura(borda, acento, .35))), ("focus", cx(ct, acento, grosso))))
    elemento("cp.destaque", cx(acento), (("disabled", cx(P["acento_off"])), ("pressed", cx(P["acento_press"])),
                                         ("active", cx(P["acento_hover"])), ("focus", cx(acento, mistura(acento, P["texto"], .55), grosso))))
    elemento("cp.perigo", cx(P["perigo_bg"], mistura(P["perigo_bg"], P["perigo_txt"], .22)),
             (("disabled", desligado), ("pressed", cx(P["perigo_hover"], P["perigo_txt"])),
              ("active", cx(P["perigo_hover"], mistura(P["perigo_bg"], P["perigo_txt"], .35))), ("focus", cx(P["perigo_bg"], acento, grosso))))
    vazio = cx(pg)
    elemento("cp.leve", vazio, (("disabled", vazio), ("pressed", cx(P["botao_press"])), ("active", cx(P["botao_hover"])),
                                ("focus", cx(pg, acento, grosso))))
    elemento("cp.campo", cx(P["campo"], borda), (("disabled", cx(P["campo_off"], borda_leve)), ("focus", cx(P["campo"], acento, grosso))))

    # ── botões e botões com lista ──────────────────────────────────────────
    def miolo_botao(elem):
        return [(elem, {"sticky": "nswe", "children": [("Button.padding", {"sticky": "nswe", "children": [
            ("Button.label", {"sticky": "nswe"})]})]})]

    estilo.layout("TButton", miolo_botao("cp.botao"))
    estilo.layout("Accent.TButton", miolo_botao("cp.destaque"))
    estilo.layout("Perigo.TButton", miolo_botao("cp.perigo"))
    estilo.layout("Ferr.TButton", miolo_botao("cp.leve"))
    estilo.layout("Faixa.TButton", miolo_botao("cp.leve"))
    estilo.configure("TButton", padding=(esc(10), esc(5)), anchor="center")
    estilo.configure("Barra.TButton", padding=(esc(8), esc(4)))
    estilo.configure("Ferr.TButton", padding=(esc(8), esc(5)), foreground=P["texto"])
    estilo.configure("Accent.TButton", padding=(esc(18), esc(7)))
    estilo.configure("Faixa.TButton", padding=(esc(6), esc(3)), width=0, font=(fonte, 9), foreground=P["titulo_sec"])
    estilo.map("Faixa.TButton", foreground=[("disabled", P["botao_off_txt"])])

    if criar:
        estilo.element_create("cp.seta", "image", _seta(raiz, esc(11), P["suave"], esc(5), 0),
                              ("disabled", _seta(raiz, esc(11), P["botao_off_txt"], esc(5), 0)), sticky="")
    for nome, elem in (("TMenubutton", "cp.botao"), ("Ferr.TMenubutton", "cp.leve")):
        estilo.layout(nome, [(elem, {"sticky": "nswe", "children": [("Menubutton.padding", {"sticky": "nswe", "children": [
            ("cp.seta", {"side": "right", "sticky": ""}), ("Menubutton.label", {"side": "left", "sticky": ""})]})]})])
    # width=0: o tema de base impõe largura mínima de 11 letras, e a seta ficava solta, longe do texto
    estilo.configure("TMenubutton", width=0, padding=(esc(10), esc(5)))
    estilo.configure("Barra.TMenubutton", padding=(esc(8), esc(4)))
    estilo.configure("Ferr.TMenubutton", padding=(esc(8), esc(5)), foreground=P["texto"])

    # ── campos ──────────────────────────────────────────────────────────────
    estilo.layout("TEntry", [("cp.campo", {"sticky": "nswe", "children": [("Entry.padding", {"sticky": "nswe", "children": [
        ("Entry.textarea", {"sticky": "nswe"})]})]})])
    estilo.configure("TEntry", padding=(esc(7), esc(5)))
    if criar:
        estilo.element_create("cp.lista", "image", _seta(raiz, esc(13), P["texto"], esc(4), esc(8)),
                              ("disabled", _seta(raiz, esc(13), P["botao_off_txt"], esc(4), esc(8))), sticky="")
    estilo.layout("TCombobox", [("cp.campo", {"sticky": "nswe", "children": [
        ("cp.lista", {"side": "right", "sticky": ""}),
        ("Combobox.padding", {"sticky": "nswe", "children": [("Combobox.textarea", {"sticky": "nswe"})]})]})])
    estilo.configure("TCombobox", padding=(esc(7), esc(4)))
    estilo.layout("TSpinbox", [("cp.campo", {"sticky": "nswe", "children": [
        ("null", {"side": "right", "sticky": "", "children": [("Spinbox.uparrow", {"side": "top", "sticky": "e"}),
                                                              ("Spinbox.downarrow", {"side": "bottom", "sticky": "e"})]}),
        ("Spinbox.padding", {"sticky": "nswe", "children": [("Spinbox.textarea", {"sticky": "nswe"})]})]})])
    estilo.configure("TSpinbox", padding=(esc(7), esc(3)), arrowsize=esc(10), background=P["campo"], bordercolor=P["campo"],
                     lightcolor=P["campo"], darkcolor=P["campo"], arrowcolor=P["texto"])

    # ── caixas de marcar e botões de opção ──────────────────────────────────
    tam, vao = esc(16), esc(7)
    contorno = mistura(borda, P["texto"], .38)
    apagada = mistura(acento, pg, .55)
    for nome_elem, redonda in (("cp.caixa", False), ("cp.opcao", True)):
        def m(estado, forte=acento, fundo_marca=P["campo"], cont=contorno):
            return _marca(raiz, tam, vao, redonda, estado, P, forte, fundo_marca, cont)

        if criar:
            estilo.element_create(
                nome_elem, "image", m("nao"),
                ("disabled", "selected", m("sim", forte=apagada)), ("disabled", m("nao", fundo_marca=P["campo_off"], cont=borda_leve)),
                ("alternate", m("meio")), ("selected", "active", m("sim", forte=P["acento_hover"])), ("selected", m("sim")),
                ("active", m("nao", cont=acento)), sticky="w")
    for nome, base, elem in (("TCheckbutton", "Checkbutton", "cp.caixa"), ("TRadiobutton", "Radiobutton", "cp.opcao")):
        estilo.layout(nome, [(base + ".padding", {"sticky": "nswe", "children": [
            (elem, {"side": "left", "sticky": ""}),
            (base + ".focus", {"side": "left", "sticky": "w", "children": [(base + ".label", {"sticky": "nswe"})]})]})])

    # ── quadros com título ──────────────────────────────────────────────────
    rq = max(4, esc(9))
    ql = 2 * rq + max(4, esc(4))
    elemento("cp.quadro", caixa(raiz, 2 * (rq + 1) + 320, 2 * (rq + 1) + 160, rq, pg, pg, mistura(borda, pg, .12)), border=rq + 1,
             padding=max(2, esc(3)), minimo=(ql, ql))
    estilo.layout("TLabelframe", [("cp.quadro", {"sticky": "nswe"})])
    estilo.configure("TLabelframe", background=pg)

    # ── abas ────────────────────────────────────────────────────────────────
    al, aa, traco = cheio_l, esc(30), max(2, esc(3))
    elemento("cp.aba", caixa(raiz, al, aa, raio, pg, pg),
             (("selected", caixa(raiz, al, aa, raio, pg, pg, baixo=(acento, traco, margem))),
              ("active", caixa(raiz, al, aa, raio, P["botao_hover"], pg))),
             border=(margem, margem, margem, traco + 1), minimo=(lado, esc(26)))
    estilo.layout("TNotebook.Tab", [("cp.aba", {"sticky": "nswe", "children": [
        ("Notebook.padding", {"side": "top", "sticky": "nswe", "children": [("Notebook.label", {"side": "top", "sticky": ""})]})]})])
    estilo.configure("TNotebook", background=pg, bordercolor=borda_leve, lightcolor=pg, darkcolor=pg, tabmargins=(0, 0, 0, esc(2)))
    estilo.configure("TNotebook.Tab", padding=(esc(11), esc(5)), background=pg, foreground=P["suave"])
    estilo.map("TNotebook.Tab", padding=[("selected", (esc(11), esc(5)))], expand=[("selected", 0)], background=[("selected", pg)],
               foreground=[("selected", P["texto"]), ("active", P["texto"])])

    # ── barras de rolagem (finas, sem setas) ────────────────────────────────
    grossura, comprimento, recuo = max(10, esc(12)), max(24, esc(28)), max(2, esc(3))
    comprido = comprimento + 160                        # imagem longa (miolo grande); o mínimo é `comprimento`

    def polegar(cor, em_pe):
        chave = ("polegar", cor, em_pe, grossura, pg)
        d = _guardados(raiz)
        if chave not in d:
            k = 4
            im = Image.new("RGB", (grossura * k, comprido * k), pg)
            ImageDraw.Draw(im).rounded_rectangle((recuo * k, 0, (grossura - recuo) * k - 1, comprido * k - 1),
                                                 radius=(grossura - 2 * recuo) * k // 2, fill=cor)
            im = im.resize((grossura, comprido), Image.LANCZOS)
            d[chave] = ImageTk.PhotoImage(im if em_pe else im.transpose(Image.TRANSPOSE), master=raiz._root())
        return d[chave]

    medio, forte = mistura(P["suave"], pg, .50), P["suave"]
    for sentido, em_pe in (("Vertical", True), ("Horizontal", False)):
        fim = grossura // 2 + 1
        elemento(f"cp.{sentido}.thumb", polegar(medio, em_pe), (("pressed", polegar(forte, em_pe)), ("active", polegar(forte, em_pe))),
                 border=(0, fim, 0, fim) if em_pe else (fim, 0, fim, 0),
                 minimo=(grossura, comprimento) if em_pe else (comprimento, grossura))
        estilo.layout(f"{sentido}.TScrollbar", [(f"{sentido}.Scrollbar.trough", {"sticky": "ns" if em_pe else "we", "children": [
            (f"cp.{sentido}.thumb", {"expand": "1", "sticky": "nswe"})]})])
        estilo.configure(f"{sentido}.TScrollbar", troughcolor=pg, bordercolor=pg, lightcolor=pg, darkcolor=pg, background=pg)

    # ── tabelas, linhas e campos de texto ───────────────────────────────────
    cab = mistura(ct, P["texto"], .05)
    estilo.configure("Treeview", bordercolor=borda_leve, lightcolor=P["campo"], darkcolor=P["campo"])
    estilo.configure("Treeview.Heading", background=cab, bordercolor=borda_leve, lightcolor=cab, darkcolor=cab, relief="flat")
    estilo.configure("TSeparator", background=borda_leve)
    estilo.configure("Horizontal.TProgressbar", bordercolor=borda_leve, troughcolor=P["botao_hover"])
    for classe in ("Text", "Listbox"):
        raiz.option_add(f"*{classe}.relief", "flat")
        raiz.option_add(f"*{classe}.borderWidth", 0)
        raiz.option_add(f"*{classe}.highlightThickness", 1)
        raiz.option_add(f"*{classe}.highlightBackground", borda)
        raiz.option_add(f"*{classe}.highlightColor", acento)


# ─────────────────────────────────────────────────────────────────────────────
#  Menu lateral
# ─────────────────────────────────────────────────────────────────────────────
class ItemMenu(tk.Canvas):
    """Um item do menu: ícone + nome, com destaque arredondado ao passar o mouse e na ferramenta aberta.
    `extras` são linhas menores embaixo (usadas nos resultados da busca): [(texto, "sub" | "motivo"), ...]."""

    def __init__(self, master, texto, nome_icone, emoji, P, esc, fonte, recolhido=False, extras=(), negrito=False):
        super().__init__(master, bg=P["nav"], highlightthickness=0, bd=0, cursor="hand2", height=esc(30), width=1)
        self.texto, self.nome_icone, self.emoji, self.P, self.esc, self.fonte = texto, nome_icone, emoji, P, esc, fonte
        self.recolhido, self.extras, self.negrito = recolhido, list(extras), negrito
        self.ativo = self.passando = False
        self.bind("<Configure>", lambda e: self.desenhar(), add="+")

    def estado(self, ativo=None, passando=None):
        mudou = False
        if ativo is not None and ativo != self.ativo:
            self.ativo, mudou = ativo, True
        if passando is not None and passando != self.passando:
            self.passando, mudou = passando, True
        if mudou:
            self.desenhar()

    def desenhar(self):
        self.delete("all")
        w = self.winfo_width()
        if w <= 1:
            return
        P, esc = self.P, self.esc
        base = esc(30)
        cor = P["nav_ativo_txt"] if self.ativo else P["nav_texto"]
        meio = base // 2
        img = icone(self, self.nome_icone, cor, esc(18)) if self.nome_icone else None
        x_icone = w // 2 if self.recolhido else esc(12)
        ancora = "center" if self.recolhido else "w"
        if img is not None:
            self.create_image(x_icone, meio, image=img, anchor=ancora)
        else:
            self.create_text(x_icone, meio, text=self.emoji, fill=cor, font=(self.fonte, 11), anchor=ancora)
        alt = base
        if not self.recolhido:
            peso = (self.fonte, 10, "bold") if (self.ativo or self.negrito) else (self.fonte, 10)
            self.create_text(esc(40), meio, text=self.texto, fill=cor, font=peso, anchor="w")
            y = base - esc(4)
            for linha, tipo in self.extras:
                motivo = tipo == "motivo"
                cor_l = P["nav_sub_ativo"] if self.ativo else P["nav_titulo"]
                item = self.create_text(esc(40), y, text=linha, anchor="nw", fill=cor_l, width=max(esc(60), w - esc(46)),
                                        font=(self.fonte, 8, "italic") if motivo else (self.fonte, 9))
                y = self.bbox(item)[3]
            if self.extras:
                alt = y + esc(6)
        fundo = P["nav_ativo"] if self.ativo else (P["nav_hover"] if self.passando else None)
        if fundo:
            r = esc(7)
            pilula = self.create_image(0, 0, image=caixa(self, w, alt - 1, r, fundo, P["nav"]), anchor="nw")
            self.tag_lower(pilula)
            if self.ativo and not self.recolhido:
                barra = P["nav_ativo_txt"] if cor_escura(P["nav"]) else P["acento"]
                self.create_rectangle(0, esc(7), esc(3), base - esc(8), fill=barra, outline="")
        if int(self.cget("height")) != alt:
            self.configure(height=alt)


class CaixaArredondada(tk.Canvas):
    """Moldura arredondada que ocupa a largura disponível; os controles vão em `self.dentro` (um tk.Frame da cor `cor`)."""

    def __init__(self, master, fora, cor, borda, altura, raio, folga):
        super().__init__(master, bg=fora, highlightthickness=0, bd=0, height=altura, width=1)
        self.fora, self.cor, self.borda, self.altura, self.raio, self.folga = fora, cor, borda, altura, raio, folga
        self.dentro = tk.Frame(self, bg=cor)
        self._janela = self.create_window(folga, altura // 2, window=self.dentro, anchor="w")
        self.bind("<Configure>", self._desenhar)

    def _desenhar(self, ev):
        self.delete("moldura")
        if ev.width <= 2 * self.folga:
            return
        img = self.create_image(0, 0, image=caixa(self, ev.width, self.altura, self.raio, self.cor, self.fora, self.borda),
                                anchor="nw", tags="moldura")
        self.tag_lower(img)
        self.itemconfigure(self._janela, width=ev.width - 2 * self.folga, height=self.altura - max(2, self.raio // 2))
