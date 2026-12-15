"""Visual do Organizador de E-mails do Outlook: o mesmo sistema de temas da Central de PDFs.

As paletas e o `aplicar_tema` abaixo são cópia do `tema_central.py` da Central (para o organizador
ficar com a mesma cara e poder ser instalado sozinho). O tema e o zoom escolhidos na Central deste
computador (%APPDATA%\\CentralPDF\\caminhos.json, só leitura) são usados como ponto de partida; o que
for escolhido em "Visual do programa" fica na configuração do próprio organizador.
"""
import os
import json
import tkinter as tk
from tkinter import ttk

FONTE = "Segoe UI"

PALETAS = {
    "neutro": {
        "nome": "Neutro claro", "desc": "Cinzas suaves e um azul-aço discreto. Calmo para trabalhar o dia todo.",
        "escuro": False,
        "fundo": "#f4f4f5", "cartao": "#ffffff", "borda": "#d4d4d8", "texto": "#27272a", "suave": "#6b6b73",
        "acento": "#35516b", "acento_hover": "#263d52", "acento_press": "#1c2e3e", "acento_txt": "#ffffff",
        "acento_off": "#a9b7c5", "titulo_sec": "#35516b",
        "nav": "#ebebed", "nav_hover": "#dfdfe2", "nav_ativo": "#d4dce6", "nav_ativo_txt": "#18181b",
        "nav_sub_ativo": "#35516b", "nav_texto": "#3f3f46", "nav_titulo": "#6b6b73", "nav_marca": "#18181b",
        "nav_busca": "#ffffff", "nav_busca_borda": "#d4d4d8", "nav_busca_txt": "#27272a",
        "campo": "#ffffff", "campo_txt": "#27272a", "campo_off": "#eeeeef",
        "botao": "#e4e4e7", "botao_hover": "#d8d8dc", "botao_press": "#c8c8ce", "botao_off": "#eeeeef", "botao_off_txt": "#a1a1aa",
        "canvas": "#e4e4e7", "visor": "#52525b", "pagina": "#ffffff", "pagina_borda": "#c4c4cc",
        "selecao": "#dbe3ec", "selecao_borda": "#35516b", "tira": "#c4c4cc", "tira_txt": "#ffffff", "tira_corte": "#dc2626",
        "sel_lista": "#35516b", "sel_lista_txt": "#ffffff", "sombra": "#3f3f46",
        "log_bg": "#fafafa", "log_fg": "#27272a", "log_ok": "#15803d", "log_erro": "#b91c1c", "log_aviso": "#b45309", "log_info": "#1d4ed8", "log_dim": "#8a8a93",
        "ajuda_bg": "#eef0f3", "ajuda_borda": "#d4d4d8", "ajuda_txt": "#35516b",
        "ok": "#15803d", "erro": "#b91c1c", "aviso": "#b45309",
        "tip_bg": "#fffbe6", "tip_fg": "#27272a",
        "perigo_bg": "#fee2e2", "perigo_txt": "#991b1b", "perigo_hover": "#fecaca",
    },
    "grafite": {
        "nome": "Grafite", "desc": "Menu lateral escuro e área de trabalho clara, com verde-petróleo.",
        "escuro": False,
        "fundo": "#f3f3f4", "cartao": "#ffffff", "borda": "#d4d4d8", "texto": "#1f2328", "suave": "#686c75",
        "acento": "#0f766e", "acento_hover": "#115e59", "acento_press": "#134e4a", "acento_txt": "#ffffff",
        "acento_off": "#8fc4be", "titulo_sec": "#0f6a63",
        "nav": "#26282c", "nav_hover": "#34373d", "nav_ativo": "#0f766e", "nav_ativo_txt": "#ffffff",
        "nav_sub_ativo": "#ccfbf1", "nav_texto": "#d4d4d8", "nav_titulo": "#9b9fa8", "nav_marca": "#ffffff",
        "nav_busca": "#34373d", "nav_busca_borda": "#4a4e57", "nav_busca_txt": "#ffffff",
        "campo": "#ffffff", "campo_txt": "#1f2328", "campo_off": "#ececee",
        "botao": "#e4e4e7", "botao_hover": "#d8d8dc", "botao_press": "#c8c8ce", "botao_off": "#eeeeef", "botao_off_txt": "#a1a1aa",
        "canvas": "#e6e6e8", "visor": "#3f4249", "pagina": "#ffffff", "pagina_borda": "#c4c4cc",
        "selecao": "#cdebe7", "selecao_borda": "#0f766e", "tira": "#c4c4cc", "tira_txt": "#ffffff", "tira_corte": "#dc2626",
        "sel_lista": "#0f766e", "sel_lista_txt": "#ffffff", "sombra": "#3f4249",
        "log_bg": "#fafafa", "log_fg": "#27272a", "log_ok": "#15803d", "log_erro": "#b91c1c", "log_aviso": "#b45309", "log_info": "#0f766e", "log_dim": "#8a8a93",
        "ajuda_bg": "#e8f3f2", "ajuda_borda": "#b7d9d6", "ajuda_txt": "#115e59",
        "ok": "#15803d", "erro": "#b91c1c", "aviso": "#b45309",
        "tip_bg": "#fffbe6", "tip_fg": "#1f2328",
        "perigo_bg": "#fee2e2", "perigo_txt": "#991b1b", "perigo_hover": "#fecaca",
    },
    "escuro": {
        "nome": "Escuro", "desc": "Tudo em cinza-escuro, bom para pouca luz e para descansar a vista.",
        "escuro": True,
        "fundo": "#1f2023", "cartao": "#2a2b2f", "borda": "#3d3f45", "texto": "#e6e6e8", "suave": "#a1a3aa",
        "acento": "#3470b2", "acento_hover": "#2c609c", "acento_press": "#244f82", "acento_txt": "#ffffff",
        "acento_off": "#35516b", "titulo_sec": "#8ab4e8",
        "nav": "#17181a", "nav_hover": "#26272b", "nav_ativo": "#3470b2", "nav_ativo_txt": "#ffffff",
        "nav_sub_ativo": "#dbe9f9", "nav_texto": "#c7c8cd", "nav_titulo": "#8d9098", "nav_marca": "#ffffff",
        "nav_busca": "#26272b", "nav_busca_borda": "#3d3f45", "nav_busca_txt": "#ffffff",
        "campo": "#303237", "campo_txt": "#e6e6e8", "campo_off": "#26272b",
        "botao": "#35373c", "botao_hover": "#41434a", "botao_press": "#4c4f57", "botao_off": "#2a2b2f", "botao_off_txt": "#6b6e75",
        "canvas": "#17181a", "visor": "#111214", "pagina": "#ffffff", "pagina_borda": "#55585f",
        "selecao": "#26405c", "selecao_borda": "#6fa8e0", "tira": "#4a4d54", "tira_txt": "#ffffff", "tira_corte": "#ef4444",
        "sel_lista": "#3470b2", "sel_lista_txt": "#ffffff", "sombra": "#0b0b0c",
        "log_bg": "#121315", "log_fg": "#e4e4e7", "log_ok": "#6ee7b7", "log_erro": "#fca5a5", "log_aviso": "#fde68a", "log_info": "#93c5fd", "log_dim": "#6b6e75",
        "ajuda_bg": "#272a30", "ajuda_borda": "#3d3f45", "ajuda_txt": "#8ab4e8",
        "ok": "#4ade80", "erro": "#f87171", "aviso": "#fbbf24",
        "tip_bg": "#3a3c42", "tip_fg": "#f1f1f3",
        "perigo_bg": "#4a2323", "perigo_txt": "#fecaca", "perigo_hover": "#5c2b2b",
    },
    "contraste": {
        "nome": "Alto contraste", "desc": "Preto e branco com bordas firmes e amarelo no que está ativo. Máxima legibilidade.",
        "escuro": False,
        "fundo": "#ffffff", "cartao": "#ffffff", "borda": "#000000", "texto": "#000000", "suave": "#333333",
        "acento": "#0b3d91", "acento_hover": "#082c69", "acento_press": "#061f4b", "acento_txt": "#ffffff",
        "acento_off": "#8a9cc0", "titulo_sec": "#0b3d91",
        "nav": "#000000", "nav_hover": "#262626", "nav_ativo": "#ffd400", "nav_ativo_txt": "#000000",
        "nav_sub_ativo": "#000000", "nav_texto": "#ffffff", "nav_titulo": "#ffd400", "nav_marca": "#ffffff",
        "nav_busca": "#000000", "nav_busca_borda": "#ffffff", "nav_busca_txt": "#ffffff",
        "campo": "#ffffff", "campo_txt": "#000000", "campo_off": "#e6e6e6",
        "botao": "#e8e8e8", "botao_hover": "#cfcfcf", "botao_press": "#b8b8b8", "botao_off": "#f0f0f0", "botao_off_txt": "#6b6b6b",
        "canvas": "#d9d9d9", "visor": "#404040", "pagina": "#ffffff", "pagina_borda": "#000000",
        "selecao": "#ffe680", "selecao_borda": "#000000", "tira": "#8c8c8c", "tira_txt": "#ffffff", "tira_corte": "#c00000",
        "sel_lista": "#0b3d91", "sel_lista_txt": "#ffffff", "sombra": "#000000",
        "log_bg": "#ffffff", "log_fg": "#000000", "log_ok": "#006400", "log_erro": "#b00000", "log_aviso": "#7a4a00", "log_info": "#0b3d91", "log_dim": "#555555",
        "ajuda_bg": "#fff9d6", "ajuda_borda": "#000000", "ajuda_txt": "#000000",
        "ok": "#006400", "erro": "#b00000", "aviso": "#7a4a00",
        "tip_bg": "#ffffcc", "tip_fg": "#000000",
        "perigo_bg": "#ffd6d6", "perigo_txt": "#7a0000", "perigo_hover": "#ffbcbc",
    },
    "azul": {
        "nome": "Azul clássico", "desc": "O visual de sempre: menu azul-marinho e destaques em azul.",
        "escuro": False,
        "fundo": "#f4f6fa", "cartao": "#ffffff", "borda": "#d9dfeb", "texto": "#1f2937", "suave": "#6b7280",
        "acento": "#2563eb", "acento_hover": "#1d4ed8", "acento_press": "#1e40af", "acento_txt": "#ffffff",
        "acento_off": "#9db8f0", "titulo_sec": "#1d4ed8",
        "nav": "#1b2438", "nav_hover": "#2a3552", "nav_ativo": "#2563eb", "nav_ativo_txt": "#ffffff",
        "nav_sub_ativo": "#dbe7ff", "nav_texto": "#cbd5e1", "nav_titulo": "#8b9ac0", "nav_marca": "#ffffff",
        "nav_busca": "#2a3552", "nav_busca_borda": "#3a4768", "nav_busca_txt": "#ffffff",
        "campo": "#ffffff", "campo_txt": "#1f2937", "campo_off": "#eceff4",
        "botao": "#e5e9f2", "botao_hover": "#d8deec", "botao_press": "#cfd6e6", "botao_off": "#eef0f5", "botao_off_txt": "#9ca3af",
        "canvas": "#e9edf5", "visor": "#4b5563", "pagina": "#ffffff", "pagina_borda": "#cbd5e1",
        "selecao": "#dbeafe", "selecao_borda": "#2563eb", "tira": "#cbd5e1", "tira_txt": "#ffffff", "tira_corte": "#dc2626",
        "sel_lista": "#2563eb", "sel_lista_txt": "#ffffff", "sombra": "#374151",
        "log_bg": "#111827", "log_fg": "#e5e7eb", "log_ok": "#6ee7b7", "log_erro": "#fca5a5", "log_aviso": "#fde68a", "log_info": "#93c5fd", "log_dim": "#6b7280",
        "ajuda_bg": "#eaf1ff", "ajuda_borda": "#bfd2fb", "ajuda_txt": "#1e3a8a",
        "ok": "#15803d", "erro": "#b91c1c", "aviso": "#b45309",
        "tip_bg": "#ffffe0", "tip_fg": "#1f2937",
        "perigo_bg": "#fee2e2", "perigo_txt": "#991b1b", "perigo_hover": "#fecaca",
    },
}
# ── Visuais coloridos (pastéis, rosa, lilás, roxo…) ──────────────────────────────────────────────────────────────────
def _mistura(a: str, b: str, t: float) -> str:
    """Cor entre a e b (t=0 → a, t=1 → b), em #rrggbb."""
    ca = [int(a[i:i + 2], 16) for i in (1, 3, 5)]
    cb = [int(b[i:i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{round(x + (y - x) * t):02x}" for x, y in zip(ca, cb))


def _paleta_pastel(nome, desc, matiz, acento, texto):
    """Visual claro tingido por uma cor suave (`matiz`), com destaque forte (`acento`) e texto escuro tingido."""
    branco, preto = "#ffffff", "#000000"
    b = PALETAS["neutro"]
    m = lambda t: _mistura(branco, matiz, t)
    p = dict(b)
    p.update({
        "nome": nome, "desc": desc, "escuro": False,
        "fundo": m(0.13), "cartao": m(0.03), "borda": m(0.55), "texto": texto, "suave": _mistura(texto, branco, 0.28),
        "acento": acento, "acento_hover": _mistura(acento, preto, 0.16), "acento_press": _mistura(acento, preto, 0.30),
        "acento_off": _mistura(acento, branco, 0.62), "titulo_sec": acento,
        "nav": m(0.30), "nav_hover": m(0.42), "nav_ativo": m(0.62), "nav_ativo_txt": texto,
        "nav_sub_ativo": acento, "nav_texto": _mistura(texto, branco, 0.12), "nav_titulo": _mistura(texto, branco, 0.30),
        "nav_marca": texto, "nav_busca": m(0.03), "nav_busca_borda": m(0.60), "nav_busca_txt": texto,
        "campo": m(0.03), "campo_txt": texto, "campo_off": m(0.18),
        "botao": m(0.34), "botao_hover": m(0.46), "botao_press": m(0.58), "botao_off": m(0.20), "botao_off_txt": _mistura(texto, branco, 0.55),
        "canvas": m(0.28), "visor": _mistura(texto, branco, 0.25), "pagina": branco, "pagina_borda": m(0.65),
        "selecao": m(0.50), "selecao_borda": acento, "tira": m(0.70),
        "sel_lista": acento, "sombra": _mistura(texto, preto, 0.2),
        "log_bg": m(0.05), "log_fg": texto, "log_info": acento,
        "ajuda_bg": m(0.22), "ajuda_borda": m(0.60), "ajuda_txt": _mistura(acento, preto, 0.25),
        "tip_bg": "#fffbe6", "tip_fg": texto,
    })
    return p


PALETAS["rosa"] = _paleta_pastel("Rosa suave", "Rosa pastel, delicado e acolhedor, com destaque em framboesa.", "#f4a6c4", "#b0306a", "#33202a")
PALETAS["lilas"] = _paleta_pastel("Lilás", "Lilás claro e leve, com destaque em violeta.", "#c8b0f0", "#6a46b5", "#2a2238")
PALETAS["menta"] = _paleta_pastel("Menta pastel", "Verde-menta fresco e suave, com destaque em verde-floresta.", "#9ad8c0", "#1f7058", "#1e2e29")
PALETAS["pessego"] = _paleta_pastel("Pêssego", "Pêssego e areia, quente e claro, com destaque em terracota.", "#f7c29c", "#a84e1c", "#33251c")
PALETAS["ceu"] = _paleta_pastel("Céu pastel", "Azul-bebê leve e calmo, com destaque em azul médio.", "#a8cff0", "#215f9e", "#1d2a38")
PALETAS["roxo"] = dict(_paleta_pastel("Roxo", "Menu lateral roxo-escuro e área de trabalho lilás clara.", "#cdbbee", "#6a3fc0", "#241a38"), **{
    "nav": "#33205f", "nav_hover": "#45307c", "nav_ativo": "#7b4fd4", "nav_ativo_txt": "#ffffff", "nav_sub_ativo": "#e7dcff",
    "nav_texto": "#e4dcf7", "nav_titulo": "#b8a8e0", "nav_marca": "#ffffff", "nav_busca": "#45307c", "nav_busca_borda": "#5b4496",
    "nav_busca_txt": "#ffffff"})
PALETAS["noite"] = dict(PALETAS["escuro"], **{
    "nome": "Noite roxa", "desc": "Escuro com tons de ameixa e violeta, aconchegante à noite.",
    "fundo": "#1d1a27", "cartao": "#282434", "borda": "#3d3750", "texto": "#e9e5f2", "suave": "#a9a3bd",
    "acento": "#7c4fd8", "acento_hover": "#6c42c4", "acento_press": "#5a37a8", "acento_off": "#4a3a78", "titulo_sec": "#b79cf2",
    "nav": "#15121d", "nav_hover": "#26212f", "nav_ativo": "#7c4fd8", "nav_sub_ativo": "#ece3ff", "nav_texto": "#cdc7dd", "nav_titulo": "#8f88a6",
    "nav_busca": "#26212f", "nav_busca_borda": "#3d3750",
    "campo": "#312c3f", "campo_txt": "#e9e5f2", "campo_off": "#26212f",
    "botao": "#383245", "botao_hover": "#453e55", "botao_press": "#524a65", "botao_off": "#282434", "botao_off_txt": "#706a85",
    "canvas": "#15121d", "visor": "#100e16", "pagina_borda": "#585070",
    "selecao": "#33295a", "selecao_borda": "#a78bfa", "tira": "#4c4560",
    "sel_lista": "#7c4fd8", "log_bg": "#120f19", "log_info": "#c4b5fd", "ajuda_bg": "#292436", "ajuda_borda": "#3d3750", "ajuda_txt": "#b79cf2",
    "tip_bg": "#3b3548", "tip_fg": "#f3f0fa", "perigo_bg": "#4a2331", "perigo_hover": "#5c2b3c"})
ORDEM_TEMAS = ["neutro", "grafite", "escuro", "contraste", "azul", "rosa", "lilas", "roxo", "noite", "menta", "pessego", "ceu"]


# ── Escolha do tema e do zoom ──────────────────────────────────────────────────────────────────────────────────────
ZOOMS = (75, 90, 100, 110, 125, 150)         # tamanhos que a pessoa pode escolher (porcentagem)
TEMA_PADRAO = "grafite"                      # se não houver escolha nem Central instalada
PAL = {}                                     # cores do tema em uso (papel -> #rrggbb); atualizado por definir()
_ESTADO = {"tema": TEMA_PADRAO, "zoom": 100, "sistema": None}


def _config_central() -> dict:
    """Lê (só leitura) o caminhos.json da Central de PDFs, se existir neste computador."""
    caminho = os.path.join(os.environ.get("APPDATA", ""), "CentralPDF", "caminhos.json")
    try:
        with open(caminho, encoding="utf-8-sig") as f:
            dados = json.load(f)
        return dados if isinstance(dados, dict) else {}
    except Exception:
        return {}


def tema_da_central() -> str:
    t = _config_central().get("tema")
    return t if t in PALETAS else TEMA_PADRAO


def zoom_da_central() -> int:
    try:
        return int(float(_config_central().get("zoom") or 100))
    except (ValueError, TypeError):
        return 100


def definir(tema_id: str = "", zoom=0):
    """Escolhe o visual: o pedido; na falta, o da Central de PDFs; na falta, o padrão."""
    tema = tema_id if tema_id in PALETAS else tema_da_central()
    try:
        z = int(zoom) if zoom else zoom_da_central()
    except (ValueError, TypeError):
        z = 100
    _ESTADO["tema"], _ESTADO["zoom"] = tema, max(50, min(200, z))
    PAL.clear()
    PAL.update(PALETAS[tema])


def tema_atual() -> str:
    return _ESTADO["tema"]


def zoom_usuario() -> int:
    return _ESTADO["zoom"]


def tornar_dpi_consciente():
    """Chamar ANTES de criar a janela: um zoom único para todas as telas (igual à Central)."""
    if os.name != "nt":
        return
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass
    _ESTADO["sistema"] = None


def escala_sistema() -> float:
    """Zoom do Windows (1.0 = 100%, 1.25 = 125%…), sem o zoom escolhido pela pessoa."""
    if _ESTADO["sistema"] is None:
        valor = 1.0
        try:
            valor = float(os.environ.get("ORGANIZADOR_ESCALA", ""))
        except ValueError:
            if os.name == "nt":
                try:
                    import ctypes
                    valor = ctypes.windll.user32.GetDpiForSystem() / 96.0
                except Exception:
                    valor = 1.0
        _ESTADO["sistema"] = max(1.0, min(3.0, valor))
    return _ESTADO["sistema"]


def escala() -> float:
    return max(0.5, min(3.0, escala_sistema() * zoom_usuario() / 100.0))


def esc(px) -> int:
    """Tamanho em pixels ajustado ao zoom do Windows e ao zoom escolhido."""
    return int(round(px * escala()))


definir()



def aplicar_tema(root: tk.Tk) -> ttk.Style:
    """Estilo único para todo o programa (todas as abas herdam). Usa a paleta do tema escolhido."""
    P = PAL
    style = ttk.Style(root)
    style.theme_use("clam")
    try:                                                    # tamanho dos textos: zoom do Windows (ou simulado) × zoom escolhido
        if os.environ.get("ORGANIZADOR_ESCALA"):
            root.tk.call("tk", "scaling", escala() * 96.0 / 72.0)
        elif zoom_usuario() != 100:
            root.tk.call("tk", "scaling", float(root.tk.call("tk", "scaling")) * zoom_usuario() / 100.0)
    except Exception:
        pass
    root.configure(bg=P["fundo"])
    root.option_add("*Font", (FONTE, 10))
    root.option_add("*TCombobox*Listbox.font", (FONTE, 10))
    # widgets "puros" do Tk (Text, Listbox, menus, lista da caixa de seleção) seguem o tema
    root.option_add("*TCombobox*Listbox.background", P["campo"])
    root.option_add("*TCombobox*Listbox.foreground", P["campo_txt"])
    root.option_add("*TCombobox*Listbox.selectBackground", P["sel_lista"])
    root.option_add("*TCombobox*Listbox.selectForeground", P["sel_lista_txt"])
    root.option_add("*Text.background", P["campo"])
    root.option_add("*Text.foreground", P["campo_txt"])
    root.option_add("*Text.insertBackground", P["campo_txt"])
    root.option_add("*Text.selectBackground", P["sel_lista"])
    root.option_add("*Text.selectForeground", P["sel_lista_txt"])
    root.option_add("*Listbox.background", P["campo"])
    root.option_add("*Listbox.foreground", P["campo_txt"])
    root.option_add("*Listbox.selectBackground", P["sel_lista"])
    root.option_add("*Listbox.selectForeground", P["sel_lista_txt"])
    root.option_add("*Menu.background", P["cartao"])
    root.option_add("*Menu.foreground", P["texto"])
    root.option_add("*Menu.activeBackground", P["sel_lista"])
    root.option_add("*Menu.activeForeground", P["sel_lista_txt"])
    root.option_add("*Menu.relief", "flat")
    root.option_add("*Menu.borderWidth", 1)

    style.configure(".", font=(FONTE, 10), background=P["fundo"], foreground=P["texto"],
                    bordercolor=P["borda"], lightcolor=P["borda"], darkcolor=P["borda"], troughcolor=P["canvas"],
                    focuscolor=P["acento"], selectbackground=P["sel_lista"], selectforeground=P["sel_lista_txt"])
    style.configure("TFrame", background=P["fundo"])
    style.configure("Cartao.TFrame", background=P["cartao"])
    style.configure("TLabel", background=P["fundo"], foreground=P["texto"])
    style.configure("Suave.TLabel", foreground=P["suave"])
    style.configure("Titulo.TLabel", font=(FONTE, 17, "bold"), foreground=P["texto"])
    style.configure("Sub.TLabel", font=(FONTE, 10), foreground=P["suave"])

    style.configure("TLabelframe", background=P["fundo"], bordercolor=P["borda"], relief="solid", borderwidth=1)
    style.configure("TLabelframe.Label", background=P["fundo"], foreground=P["titulo_sec"], font=(FONTE, 10, "bold"))
    style.configure("TSeparator", background=P["borda"])

    campo = dict(fieldbackground=P["campo"], foreground=P["campo_txt"], bordercolor=P["borda"],
                 lightcolor=P["borda"], darkcolor=P["borda"], insertcolor=P["campo_txt"])
    style.configure("TEntry", padding=esc(4), **campo)
    style.map("TEntry", bordercolor=[("focus", P["acento"])], lightcolor=[("focus", P["acento"])],
              fieldbackground=[("disabled", P["campo_off"])], foreground=[("disabled", P["botao_off_txt"])])
    style.configure("TSpinbox", padding=esc(3), arrowcolor=P["texto"], **campo)
    style.map("TSpinbox", bordercolor=[("focus", P["acento"])], fieldbackground=[("disabled", P["campo_off"])])
    style.configure("TCombobox", padding=esc(3), arrowcolor=P["texto"], background=P["botao"], **campo)
    style.map("TCombobox", bordercolor=[("focus", P["acento"])],
              fieldbackground=[("readonly", P["campo"]), ("disabled", P["campo_off"])],
              foreground=[("readonly", P["campo_txt"]), ("disabled", P["botao_off_txt"])],
              selectbackground=[("readonly", P["campo"])], selectforeground=[("readonly", P["campo_txt"])],
              background=[("active", P["botao_hover"]), ("readonly", P["botao"])])

    for estilo in ("TCheckbutton", "TRadiobutton"):
        style.configure(estilo, background=P["fundo"], foreground=P["texto"], indicatorbackground=P["campo"],
                        indicatorforeground=P["acento"], upperbordercolor=P["borda"], lowerbordercolor=P["borda"])
        style.map(estilo, background=[("active", P["fundo"])], foreground=[("disabled", P["botao_off_txt"])],
                  indicatorbackground=[("selected", P["campo"]), ("active", P["campo"])],
                  indicatorcolor=[("selected", P["acento"])])

    style.configure("TButton", padding=(esc(10), esc(5)), background=P["botao"], foreground=P["texto"], bordercolor=P["borda"],
                    focusthickness=0, relief="flat")
    style.map("TButton",
              background=[("disabled", P["botao_off"]), ("pressed", P["botao_press"]), ("active", P["botao_hover"])],
              foreground=[("disabled", P["botao_off_txt"])])
    style.configure("TMenubutton", padding=(esc(10), esc(5)), background=P["botao"], foreground=P["texto"], bordercolor=P["borda"],
                    arrowcolor=P["texto"], relief="flat")
    style.map("TMenubutton", background=[("disabled", P["botao_off"]), ("active", P["botao_hover"])],
              foreground=[("disabled", P["botao_off_txt"])])
    style.configure("Barra.TButton", padding=(esc(7), esc(3)))          # botões das barras de ferramentas (mais compactos)
    style.configure("Barra.TMenubutton", padding=(esc(7), esc(3)))
    style.configure("Accent.TButton", padding=(esc(18), esc(8)), background=P["acento"], foreground=P["acento_txt"],
                    font=(FONTE, 10, "bold"), bordercolor=P["acento"])
    style.map("Accent.TButton",
              background=[("disabled", P["acento_off"]), ("pressed", P["acento_press"]), ("active", P["acento_hover"])],
              foreground=[("disabled", P["acento_txt"])])
    style.configure("Perigo.TButton", background=P["perigo_bg"], foreground=P["perigo_txt"])
    style.map("Perigo.TButton", background=[("active", P["perigo_hover"]), ("disabled", P["botao_off"])],
              foreground=[("disabled", P["botao_off_txt"])])

    style.configure("Horizontal.TProgressbar", troughcolor=P["canvas"], background=P["acento"],
                    bordercolor=P["borda"], lightcolor=P["acento"], darkcolor=P["acento"])
    style.configure("Treeview", rowheight=esc(24), background=P["campo"], fieldbackground=P["campo"], foreground=P["campo_txt"],
                    bordercolor=P["borda"])
    style.map("Treeview", background=[("selected", P["sel_lista"])], foreground=[("selected", P["sel_lista_txt"])])
    style.configure("Treeview.Heading", font=(FONTE, 10, "bold"), background=P["botao"], foreground=P["texto"],
                    padding=esc(4), relief="flat")
    style.map("Treeview.Heading", background=[("active", P["botao_hover"])])
    style.configure("TNotebook", background=P["fundo"], bordercolor=P["borda"])
    style.configure("TNotebook.Tab", padding=(esc(12), esc(5)), background=P["botao"], foreground=P["texto"])
    style.map("TNotebook.Tab", background=[("selected", P["cartao"]), ("active", P["botao_hover"])],
              foreground=[("selected", P["texto"])])
    for sentido in ("Vertical", "Horizontal"):
        style.configure(f"{sentido}.TScrollbar", background=P["botao_press"], troughcolor=P["fundo"], bordercolor=P["fundo"],
                        arrowcolor=P["suave"], relief="flat")
        style.map(f"{sentido}.TScrollbar", background=[("active", P["suave"]), ("pressed", P["suave"])])
    style.configure("TScale", background=P["fundo"], troughcolor=P["canvas"])
    return style


class Tooltip:
    """Balão ao passar o mouse (mesmas cores do tema)."""

    def __init__(self, widget, texto):
        self.widget, self.texto, self.janela = widget, texto, None
        widget.bind("<Enter>", self._mostrar, add="+")
        widget.bind("<Leave>", self._esconder, add="+")

    def _mostrar(self, _e=None):
        if self.janela or not self.texto:
            return
        x = self.widget.winfo_rootx() + 16
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        self.janela = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        tk.Label(tw, text=self.texto, justify="left", background=PAL["tip_bg"], foreground=PAL["tip_fg"],
                 relief="solid", borderwidth=1, font=(FONTE, 9), wraplength=esc(420), padx=8, pady=5).pack()

    def _esconder(self, _e=None):
        if self.janela:
            self.janela.destroy()
            self.janela = None


class AjudaRecolhivel(tk.Frame):
    """Cartão de ajuda que se recolhe pelo título: sintaxe à esquerda, explicação ao lado (como na Central)."""

    def __init__(self, parent, titulo, itens, nota="", aberto=True):
        super().__init__(parent, bg=PAL["fundo"])
        self.titulo, self.aberto = titulo, bool(aberto)
        self.cab = tk.Label(self, text="", fg=PAL["titulo_sec"], bg=PAL["fundo"],
                            font=(FONTE, 9, "bold"), cursor="hand2", anchor="w")
        self.cab.pack(fill="x")
        self.cab.bind("<Button-1>", lambda e: self.alternar())

        self.card = tk.Frame(self, bg=PAL["ajuda_bg"], highlightthickness=1, highlightbackground=PAL["ajuda_borda"])
        self._explicacoes = []
        for i, (sintaxe, explicacao) in enumerate(itens):
            tk.Label(self.card, text=sintaxe, bg=PAL["ajuda_bg"], fg=PAL["ajuda_txt"], font=("Consolas", 9, "bold"),
                     anchor="nw", justify="left").grid(row=i, column=0, sticky="nw", padx=(12, 8), pady=(6 if i == 0 else 2, 2))
            tk.Label(self.card, text="→", bg=PAL["ajuda_bg"], fg=PAL["suave"], font=(FONTE, 9),
                     anchor="nw").grid(row=i, column=1, sticky="nw", pady=(6 if i == 0 else 2, 2))
            lbl = tk.Label(self.card, text=explicacao, bg=PAL["ajuda_bg"], fg=PAL["texto"], font=(FONTE, 9),
                           anchor="nw", justify="left", wraplength=esc(480))
            lbl.grid(row=i, column=2, sticky="nw", padx=(8, 12), pady=(6 if i == 0 else 2, 2))
            self._explicacoes.append(lbl)
        if nota:
            tk.Label(self.card, text=nota, bg=PAL["ajuda_bg"], fg=PAL["suave"], font=(FONTE, 8, "italic"),
                     anchor="w", justify="left", wraplength=esc(700)).grid(
                row=len(itens), column=0, columnspan=3, sticky="w", padx=12, pady=(4, 8))
        self.card.columnconfigure(2, weight=1)
        self.card.bind("<Configure>", self._ajustar)
        self._atualizar()

    def _ajustar(self, e):
        largura = max(240, e.width - self.card.grid_bbox(0, 0)[2] - 60)       # a explicação ocupa o que sobra
        for lbl in self._explicacoes:
            lbl.config(wraplength=largura)

    def alternar(self):
        self.aberto = not self.aberto
        self._atualizar()

    def _atualizar(self):
        self.cab.config(text=("▾ " if self.aberto else "▸ ") + self.titulo)
        if self.aberto:
            self.card.pack(fill="x", pady=(3, 4))
        else:
            self.card.pack_forget()
