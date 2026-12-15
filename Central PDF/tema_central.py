# -*- coding: utf-8 -*-
"""
tema_central.py — visual compartilhado das "Centrais" (Editor Central de PDF,
Editor de Rescisão…): paleta, estilo ttk, AbaBase (log colorido, progresso,
cancelar, desfazer) e JanelaCentral (menu lateral + cabeçalho + Como usar).
"""
import json
import os
import threading
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

try:
    from desfazer import Diario
except Exception:          # sem desfazer.py o programa funciona, só sem o botão
    Diario = None

try:                       # desenho dos controles e ícones; sem o módulo, fica o visual simples
    import visual_central
except Exception:
    visual_central = None

try:                       # caminhos únicos, logs em arquivo e versão/atualização (módulos cpdf_*.py)
    import cpdf_caminhos as caminhos
    import cpdf_logs
    import cpdf_versao
    from cpdf_logs import RegistroMixin
except Exception:
    caminhos = cpdf_logs = cpdf_versao = None

    class RegistroMixin:       # versão vazia: tudo continua funcionando, só sem log em arquivo
        _registro = None

        def _reg_iniciar(self, *a, **k): pass
        def _reg_escrever(self, *a, **k): pass
        def _reg_erro(self): pass
        def _reg_fim(self, *a, **k): pass


def criar_planilha_vazia(caminho: str):
    """Cria uma planilha de clientes/funcionários nova, só com o cabeçalho."""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Base"
    ws.append(["RE", "NOME", "CARGO", "ENTRADA"])
    for col, larg in (("A", 12), ("B", 42), ("C", 26), ("D", 14)):
        ws.column_dimensions[col].width = larg
    os.makedirs(os.path.dirname(os.path.abspath(caminho)), exist_ok=True)
    wb.save(caminho)
    wb.close()

# ── Sem "telas pretas piscando" ────────────────────────────────────────────────
# Cada chamada ao Tesseract/Poppler abre um processo; no Windows, sem console
# (pyw/pythonw), cada um faz uma janela preta piscar — e ainda custa tempo.
# Aqui todos os subprocessos passam a abrir sem janela. Roda uma vez, ao importar.
def _sem_janela_de_console():
    import subprocess
    import sys
    if os.name != "nt":
        return
    if not getattr(subprocess.Popen, "_sem_janela", False):
        class _PopenSemJanela(subprocess.Popen):
            _sem_janela = True

            def __init__(self, *args, **kwargs):
                kwargs["creationflags"] = kwargs.get("creationflags", 0) | 0x08000000  # CREATE_NO_WINDOW
                super().__init__(*args, **kwargs)
        subprocess.Popen = _PopenSemJanela
    # bibliotecas que fizeram "from subprocess import Popen" antes do patch
    for nome, mod in list(sys.modules.items()):
        if nome.split(".")[0] in ("pdf2image", "pytesseract") and getattr(mod, "Popen", None) is not None:
            try:
                mod.Popen = subprocess.Popen
            except Exception:
                pass


_sem_janela_de_console()


# ── Ícone da janela e da barra de tarefas (Windows) ───────────────────────────
# ── Zoom do Windows (125%, 150%…) ──────────────────────────────────────────────────────────────────────────────────
# Sem isto o Windows "estica" a janela e o texto fica borrado. Aqui o programa avisa que cuida do zoom sozinho (texto
# nítido) e os tamanhos fixos em pixels (menu lateral, painéis, tabelas, janelas) passam por esc(), que multiplica pelo zoom.
# Para testar sem mexer no Windows: variável de ambiente CPDF_ESCALA=1.5
_ESCALA = {"v": None}


def tornar_dpi_consciente():
    if os.name != "nt":
        return
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)            # "System aware": um zoom para todas as telas
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass
    _ESCALA["v"] = None


ZOOMS = (75, 90, 100, 110, 125, 150)         # tamanhos que a pessoa pode escolher (porcentagem)
_ZOOM = {"v": None}


def zoom_usuario() -> int:
    """Zoom escolhido pela pessoa em 'Visual / tamanho' (100 = normal; 75 mostra mais coisas; 125 mostra maior)."""
    if _ZOOM["v"] is None:
        try:
            v = int(float(caminhos.get("zoom") or 100)) if caminhos else 100
        except (ValueError, TypeError):
            v = 100
        _ZOOM["v"] = max(50, min(200, v))
    return _ZOOM["v"]


def definir_zoom(v) -> bool:
    """Grava o zoom (vale para todos os programas deste computador, na próxima abertura)."""
    if not caminhos:
        return False
    ok = bool(caminhos.set("zoom", str(int(v)), so_se_existir=False))
    _ZOOM["v"] = None
    return ok


def zoom_vizinho(passo: int) -> int:
    """O próximo (passo=+1) ou o anterior (-1) da lista ZOOMS em relação ao zoom atual."""
    atual = zoom_usuario()
    if passo > 0:
        return next((z for z in ZOOMS if z > atual), ZOOMS[-1])
    return next((z for z in reversed(ZOOMS) if z < atual), ZOOMS[0])


def escala_sistema() -> float:
    """Zoom do Windows (1.0 = 100%, 1.25 = 125%…), sem o zoom escolhido pela pessoa."""
    if _ESCALA["v"] is None:
        valor = 1.0
        try:
            valor = float(os.environ.get("CPDF_ESCALA", ""))
        except ValueError:
            if os.name == "nt":
                try:
                    import ctypes
                    valor = ctypes.windll.user32.GetDpiForSystem() / 96.0
                except Exception:
                    valor = 1.0
        _ESCALA["v"] = max(1.0, min(3.0, valor))
    return _ESCALA["v"]


def escala() -> float:
    """Fator total de tamanho: zoom do Windows × zoom escolhido pela pessoa."""
    return max(0.5, min(3.0, escala_sistema() * zoom_usuario() / 100.0))


def esc(px) -> int:
    """Tamanho em pixels ajustado ao zoom do Windows."""
    return int(round(px * escala()))


_RODA = {"acum": 0.0, "t": 0.0}


def passos_roda(ev) -> int:
    """Quantos passos de rolagem vale um evento <MouseWheel> (positivo = descer; use em yview_scroll(..., "units")).
    A roda comum manda 120 por clique (= 1 passo). O touchpad de dois dedos manda muitos eventos pequenos (10–30): com
    int(-delta / 120) cada um virava 0 e a tela não rolava. Aqui os pedacinhos se somam e o passo sai quando completa 120."""
    d = getattr(ev, "delta", 0) or 0
    agora = time.monotonic()
    a = _RODA["acum"]
    if agora - _RODA["t"] > 0.5 or (a and (a > 0) != (d > 0)):      # parou um tempo ou inverteu o sentido: recomeça
        a = 0.0
    _RODA["t"] = agora
    a += d
    n = int(a / 120)
    _RODA["acum"] = a - n * 120
    return -n


_ROLAVEIS = {}                # caminho do canvas -> (canvas, condição opcional)
_RODA_LIGADA = [None]         # interpretador Tk em que o tratador global já foi ligado
_COM_ROLAGEM_PROPRIA = ("Text", "Listbox", "Treeview")


def _tratar_roda(ev):
    """Roda/touchpad: acha o que está SOB o ponteiro e rola o canvas rolável mais próximo que o contém. Itens internos (rótulos, botões,
    campos…) não rolam sozinhos; por isso a rolagem não pode ficar só no canvas. Texto/lista/tabela com barra própria e canvas com
    rolagem própria (miniaturas da Mesa) ficam por conta deles."""
    try:
        w = ev.widget.winfo_containing(ev.x_root, ev.y_root) or ev.widget
    except Exception:
        w = ev.widget
    while w is not None:
        try:
            reg = _ROLAVEIS.get(str(w))
            if reg is not None:
                cv, quando = reg
                if not cv.winfo_exists():
                    _ROLAVEIS.pop(str(w), None)
                    return
                if quando is not None and not quando():
                    return
                y0, y1 = cv.yview()
                if y0 <= 0.0 and y1 >= 1.0:           # cabe inteiro: nada para rolar
                    return
                n = passos_roda(ev)
                if n:
                    cv.yview_scroll(n, "units")
                return
            cls = w.winfo_class()
            # outro canvas COM rolagem própria (miniaturas da Mesa…) fica por conta dele. Canvas que é só desenho (itens do menu,
            # caixas arredondadas) não rola nada: segue procurando quem o contém, senão a roda "morre" em cima dele.
            if cls == "Canvas" and (w.bind("<MouseWheel>") or str(w.cget("yscrollcommand"))):
                return
            if cls in _COM_ROLAGEM_PROPRIA:
                try:
                    y0, y1 = w.yview()
                    if not (y0 <= 0.0 and y1 >= 1.0):   # tem o que rolar: o próprio Tk trata
                        return
                except Exception:
                    pass
            if cls in ("Toplevel", "Tk"):
                return
            w = w.master
        except tk.TclError:
            return


def rolagem_da_roda(canvas, quando=None):
    """Liga a roda do mouse e o touchpad de dois dedos ao `canvas`: rola com o ponteiro sobre ele OU sobre qualquer item dentro dele.
    `quando` (opcional): função que diz se a rolagem está valendo agora. Chame uma vez por canvas, sem bind/unbind de <Enter>/<Leave>."""
    _ROLAVEIS[str(canvas)] = (canvas, quando)
    if _RODA_LIGADA[0] is not canvas.tk:
        _RODA_LIGADA[0] = canvas.tk
        canvas.bind_all("<MouseWheel>", _tratar_roda, add="+")
    ativar_touchpad(canvas)


# ── touchpad no Tk 9 ─────────────────────────────────────────────────────────────────────────────────────────────────
# O Python 3.14 traz o Tk 9. Nele a roda comum continua sendo <MouseWheel>, mas o touchpad de dois dedos (passos pequenos) chega como
# <TouchpadScroll>, que nenhuma das nossas rolagens ouvia: só as barras de rolagem (que o Tk 9 trata sozinho) respondiam.
# Solução em um lugar só: o <TouchpadScroll> vira <MouseWheel> no item sob o ponteiro; assim toda rolagem e todo zoom (Ctrl) que já
# existem passam a funcionar com o touchpad, sem mexer em cada tela.
_TOQUE = {"ligado": None, "acum": 0.0}
_TOQUE_PASSO = 80                                   # soma de deltas do touchpad que vale um "clique" de roda (120 = 1 clique da roda comum)
_VALOR_NA_RODA = ("TCombobox", "TSpinbox", "TScale", "Spinbox", "Scale")   # a roda trocaria o valor do campo em vez de rolar a tela


def _encaminhar_toque(ev):
    try:
        w = ev.widget.winfo_containing(ev.x_root, ev.y_root) or ev.widget
        par = w.tk.call("tk::PreciseScrollDeltas", ev.delta)          # (dx, dy); vem como tupla ou como texto "dx dy"
        par = par.split() if isinstance(par, str) else list(par)
        dy = int(float(par[1]))
    except Exception:
        return
    try:
        cls = w.winfo_class()
        if w.bind_class(cls, "<TouchpadScroll>"):          # Texto, lista, tabela e barras: o Tk já rola sozinho, se houver o que rolar
            try:
                y0, y1 = w.yview()
                if not (y0 <= 0.0 and y1 >= 1.0):
                    return
            except Exception:
                if cls.endswith("crollbar"):
                    return
        a = _TOQUE["acum"]
        if a and (a > 0) != (dy > 0):                      # inverteu o sentido: recomeça a soma
            a = 0.0
        a += dy
        n = int(a / _TOQUE_PASSO)
        _TOQUE["acum"] = a - n * _TOQUE_PASSO
        if not n:
            return
        alvo = w
        while alvo is not None and alvo.winfo_class() in _VALOR_NA_RODA:
            alvo = alvo.master
        alvo = alvo or w
        estado = ev.state if isinstance(ev.state, int) else 0
        for _ in range(abs(n)):
            alvo.event_generate("<MouseWheel>", delta=120 if n > 0 else -120, state=estado, rootx=ev.x_root, rooty=ev.y_root,
                                x=ev.x_root - alvo.winfo_rootx(), y=ev.y_root - alvo.winfo_rooty())
    except tk.TclError:
        return


def ativar_touchpad(widget):
    """Liga, uma vez por janela principal, o encaminhador <TouchpadScroll> → <MouseWheel> (só existe a partir do Tk 9)."""
    if _TOQUE["ligado"] is widget.tk:
        return
    _TOQUE["ligado"] = widget.tk
    try:
        widget.bind_all("<TouchpadScroll>", _encaminhar_toque, add="+")
    except tk.TclError:
        return                                              # Tk 8.6: o touchpad já chega como <MouseWheel>, que as rolagens tratam
    for cls in ("TCombobox",):                              # sem isto, rolar a tela com o ponteiro sobre uma caixa troca o valor dela
        try:
            widget.bind_class(cls, "<TouchpadScroll>", lambda e: None)
        except tk.TclError:
            pass


def caber(win, largura, altura):
    """(largura, altura) em pixels: o tamanho pedido (em 100%) ajustado ao zoom e limitado ao tamanho da tela."""
    try:
        tela_l, tela_a = win.winfo_screenwidth(), win.winfo_screenheight()
    except Exception:
        tela_l, tela_a = 100000, 100000
    return min(esc(largura), tela_l - 16), min(esc(altura), tela_a - 72)


def tam_janela(win, largura, altura) -> str:
    """Texto 'LxA' para .geometry(), ajustado ao zoom e à tela."""
    larg, alt = caber(win, largura, altura)
    return f"{larg}x{alt}"


def definir_app_id(app_id):
    """Deve ser chamado ANTES de criar a janela: liga o tratamento do zoom e, com o ID, o Windows deixa de agrupar a
    janela sob o 'python' e mostra o ícone do programa na barra de tarefas."""
    tornar_dpi_consciente()
    if os.name != "nt" or not app_id:
        return
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(app_id)
    except Exception:
        pass


def semear_config(destino):
    """Primeira abertura: se ainda não existe o arquivo de configuração e o pacote traz um
    padrão (pasta 'padrao' ao lado do programa, mesmo nome do arquivo), copia-o para cá.
    Quem já tem configuração própria nunca é sobrescrito."""
    try:
        if os.path.exists(destino):
            return
        base = os.path.dirname(os.path.abspath(__file__))
        origem = os.path.join(base, "padrao", os.path.basename(destino))
        if os.path.isfile(origem):
            import shutil
            shutil.copy2(origem, destino)
    except Exception:
        pass


def poppler_embutido():
    """Pasta 'bin' do Poppler que acompanha o pacote (pasta 'poppler' ao lado do programa).
    '' se o pacote não trouxer — aí vale o Poppler do sistema/PATH, como sempre."""
    base = os.path.dirname(os.path.abspath(__file__))
    for sub in (os.path.join("poppler", "Library", "bin"), os.path.join("poppler", "bin")):
        p = os.path.join(base, sub)
        if os.path.isfile(os.path.join(p, "pdftoppm.exe")):
            return p
    return ""


def aplicar_icone(janela, nome_ico):
    """Coloca o .ico (pasta 'icones' ao lado do programa, ou na própria pasta) no título
    da janela e na barra de tarefas. Sem o arquivo, segue com o ícone padrão."""
    if not nome_ico:
        return None
    base = os.path.dirname(os.path.abspath(__file__))
    for cand in (os.path.join(base, "icones", nome_ico), os.path.join(base, nome_ico)):
        if os.path.isfile(cand):
            try:
                janela.iconbitmap(default=cand)
            except Exception:
                pass
            return cand
    return None

# ── Paleta e temas ─────────────────────────────────────────────────────────────
# Cinco visuais. O escolhido fica em caminhos.json ("tema") e vale para TODOS os programas deste computador;
# a troca é feita pela janela "🎨 Visual" (aplica reiniciando o programa, para tudo mudar por igual).
# Cada cor tem um PAPEL (fundo, cartão, acento, menu lateral…); o código usa os COR_* abaixo, nunca o valor direto.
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
TEMA_PADRAO = "neutro"


def _tema_escolhido() -> str:
    try:
        t = caminhos.get("tema") if caminhos else ""
    except Exception:
        t = ""
    return t if t in PALETAS else TEMA_PADRAO


TEMA_ID = _tema_escolhido()
PALETA = PALETAS[TEMA_ID]


def paleta() -> dict:
    """Cores do tema em uso (papel → #rrggbb)."""
    return PALETA


def definir_tema(tema_id: str) -> bool:
    """Grava o tema escolhido (vale para todos os programas deste computador, na próxima abertura)."""
    if tema_id not in PALETAS or not caminhos:
        return False
    return bool(caminhos.set("tema", tema_id, so_se_existir=False))


# Nomes antigos (usados em todo o código) → papéis da paleta
COR_FUNDO, COR_CARTAO, COR_BORDA = PALETA["fundo"], PALETA["cartao"], PALETA["borda"]
COR_TEXTO, COR_TEXTO_SUAVE = PALETA["texto"], PALETA["suave"]
COR_ACENTO, COR_ACENTO_ESC = PALETA["acento"], PALETA["titulo_sec"]
COR_ACENTO_HOVER, COR_ACENTO_TXT = PALETA["acento_hover"], PALETA["acento_txt"]
COR_NAV, COR_NAV_HOVER, COR_NAV_ATIVO = PALETA["nav"], PALETA["nav_hover"], PALETA["nav_ativo"]
COR_NAV_ATIVO_TXT, COR_NAV_SUB_ATIVO = PALETA["nav_ativo_txt"], PALETA["nav_sub_ativo"]
COR_NAV_TEXTO, COR_NAV_TITULO, COR_NAV_MARCA = PALETA["nav_texto"], PALETA["nav_titulo"], PALETA["nav_marca"]
COR_NAV_BUSCA, COR_NAV_BUSCA_BORDA, COR_NAV_BUSCA_TXT = PALETA["nav_busca"], PALETA["nav_busca_borda"], PALETA["nav_busca_txt"]
COR_CAMPO, COR_CAMPO_TXT, COR_CAMPO_OFF = PALETA["campo"], PALETA["campo_txt"], PALETA["campo_off"]
COR_BOTAO, COR_BOTAO_HOVER, COR_BOTAO_PRESS = PALETA["botao"], PALETA["botao_hover"], PALETA["botao_press"]
COR_BOTAO_OFF, COR_BOTAO_OFF_TXT = PALETA["botao_off"], PALETA["botao_off_txt"]
COR_CANVAS, COR_VISOR, COR_PAGINA, COR_PAGINA_BORDA = PALETA["canvas"], PALETA["visor"], PALETA["pagina"], PALETA["pagina_borda"]
COR_SELECAO, COR_SELECAO_BORDA = PALETA["selecao"], PALETA["selecao_borda"]
COR_TIRA, COR_TIRA_TXT, COR_TIRA_CORTE = PALETA["tira"], PALETA["tira_txt"], PALETA["tira_corte"]
COR_LOG_BG, COR_LOG_FG = PALETA["log_bg"], PALETA["log_fg"]
COR_AJUDA_BG, COR_AJUDA_BORDA, COR_AJUDA_TXT = PALETA["ajuda_bg"], PALETA["ajuda_borda"], PALETA["ajuda_txt"]
COR_OK, COR_ERRO, COR_AVISO = PALETA["ok"], PALETA["erro"], PALETA["aviso"]


def aplicar_tema(root: tk.Tk) -> ttk.Style:
    """Estilo único para todo o programa (todas as abas herdam). Usa a paleta do tema escolhido."""
    P = PALETA
    style = ttk.Style(root)
    style.theme_use("clam")
    ativar_touchpad(root)                                   # rolagem de dois dedos no Tk 9 (vale para a janela e todos os diálogos)
    try:                                                    # tamanho dos textos: zoom do Windows (ou simulado) × zoom escolhido
        if os.environ.get("CPDF_ESCALA"):
            root.tk.call("tk", "scaling", escala() * 96.0 / 72.0)
        elif zoom_usuario() != 100:
            root.tk.call("tk", "scaling", float(root.tk.call("tk", "scaling")) * zoom_usuario() / 100.0)
    except Exception:
        pass
    root.configure(bg=P["fundo"])
    # fonte padrão: pelas fontes nomeadas do Tk (e NÃO por option_add("*Font"), que sobrepunha a fonte dos estilos ttk e deixava
    # títulos como "Titulo.TLabel" com 10 pt em vez de 17 pt)
    try:
        import tkinter.font as _tkfont
        for _nome in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkTooltipFont", "TkIconFont"):
            _tkfont.nametofont(_nome).configure(family=FONTE, size=10)
        _tkfont.nametofont("TkHeadingFont").configure(family=FONTE, size=10)
        _tkfont.nametofont("TkCaptionFont").configure(family=FONTE, size=10, weight="bold")
    except Exception:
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
    # botões "chapados" das barras do Editar PDF: sem moldura até passar o mouse (visual limpo, como nos editores modernos)
    for _est in ("Ferr.TButton", "Ferr.TMenubutton"):
        style.configure(_est, padding=(esc(9), esc(5)), background=P["fundo"], foreground=P["texto"], bordercolor=P["fundo"],
                        lightcolor=P["fundo"], darkcolor=P["fundo"], relief="flat", focusthickness=0)
    style.configure("Ferr.TMenubutton", arrowcolor=P["suave"])
    style.map("Ferr.TButton",
              background=[("disabled", P["fundo"]), ("pressed", P["botao_press"]), ("active", P["botao_hover"])],
              bordercolor=[("active", P["botao_hover"])], lightcolor=[("active", P["botao_hover"])],
              darkcolor=[("active", P["botao_hover"])], foreground=[("disabled", P["botao_off_txt"])])
    style.map("Ferr.TMenubutton",
              background=[("disabled", P["fundo"]), ("pressed", P["botao_press"]), ("active", P["botao_hover"])],
              bordercolor=[("active", P["botao_hover"])], lightcolor=[("active", P["botao_hover"])],
              darkcolor=[("active", P["botao_hover"])], foreground=[("disabled", P["botao_off_txt"])])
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
    if visual_central is not None:                          # controles arredondados; se falhar, fica o desenho acima
        try:
            visual_central.aplicar_controles(root, style, P, esc, FONTE)
        except Exception as e:
            print(f"Visual novo indisponível: {e}")
    return style



def reiniciar_programa(janela, antes=None):
    """Fecha este programa e o abre de novo (é assim que um novo visual passa a valer em tudo, de uma vez).
    `antes` salva o que for preciso (configurações) antes de fechar."""
    import subprocess
    import sys
    try:
        if antes:
            antes()
    except Exception:
        pass
    try:
        # instalado (CentralPDF.exe): sys.argv[0] é o próprio .exe, que já é o sys.executable; rodando pelo Python: argv[0] é o script
        argumentos = sys.argv[1:] if getattr(sys, "frozen", False) else sys.argv
        subprocess.Popen([sys.executable] + argumentos, cwd=os.getcwd())
    except Exception as e:
        messagebox.showerror("Visual", f"Não consegui reabrir sozinho ({e}).\nFeche o programa e abra de novo.", parent=janela)
        return
    janela.destroy()


def tutorial_feito(chave: str) -> bool:
    try:
        return bool(caminhos and caminhos.get("tutorial_" + chave))
    except Exception:
        return False


def tutorial_automatico(chave: str, primeira_vez: bool) -> bool:
    """O tutorial abre sozinho só na 1ª instalação (e só uma vez). CPDF_SEM_TUTORIAL=1 desliga (testes)."""
    return bool(primeira_vez and not os.environ.get("CPDF_SEM_TUTORIAL") and not tutorial_feito(chave))


def dialogo_tutorial(master, titulo: str, passos, chave: str = ""):
    """Tutorial rápido e PULÁVEL, em passos. `passos` = [(título, texto, ação|None)]; a ação roda ao entrar no passo
    (ex.: abrir a ferramenta que está sendo explicada). Ao terminar ou pular, lembra (chave) para não abrir sozinho de novo."""
    win = tk.Toplevel(master)
    win.title(titulo)
    win.transient(master)
    win.resizable(False, False)
    win.configure(bg=PALETA["cartao"])
    larg, alt = esc(470), esc(300)
    n = len(passos)
    estado = {"i": 0}
    borda = tk.Frame(win, bg=PALETA["acento"], height=esc(4))
    borda.pack(fill="x")
    corpo = tk.Frame(win, bg=PALETA["cartao"])
    corpo.pack(fill="both", expand=True, padx=esc(22), pady=(esc(14), 0))
    lbl_passo = tk.Label(corpo, bg=PALETA["cartao"], fg=PALETA["suave"], font=(FONTE, 9, "bold"), anchor="w")
    lbl_passo.pack(fill="x")
    lbl_titulo = tk.Label(corpo, bg=PALETA["cartao"], fg=PALETA["texto"], font=(FONTE, 14, "bold"), anchor="w", justify="left",
                          wraplength=larg - esc(50))
    lbl_titulo.pack(fill="x", pady=(esc(4), esc(6)))
    lbl_texto = tk.Label(corpo, bg=PALETA["cartao"], fg=PALETA["texto"], font=(FONTE, 10), anchor="nw", justify="left",
                         wraplength=larg - esc(50))
    lbl_texto.pack(fill="both", expand=True)
    rod = tk.Frame(win, bg=PALETA["cartao"])
    rod.pack(fill="x", padx=esc(22), pady=esc(14))
    lbl_pontos = tk.Label(rod, bg=PALETA["cartao"], fg=PALETA["acento"], font=(FONTE, 11))
    lbl_pontos.pack(side="left")

    def lembrar():
        if chave and caminhos:
            try:
                caminhos.set("tutorial_" + chave, "1", so_se_existir=False)
            except Exception:
                pass

    def fechar(*_):
        lembrar()
        win.destroy()

    def mostrar(i):
        estado["i"] = i
        t_, txt, acao = passos[i]
        lbl_passo.config(text=f"PASSO {i + 1} DE {n}")
        lbl_titulo.config(text=t_)
        lbl_texto.config(text=txt)
        lbl_pontos.config(text="  ".join("●" if k == i else "○" for k in range(n)))
        btn_ant.config(state="normal" if i > 0 else "disabled")
        btn_prox.config(text="Concluir ✔" if i == n - 1 else "Próximo ▶")
        if acao:
            try:
                acao()
            except Exception:
                pass

    def proximo(*_):
        if estado["i"] >= n - 1:
            fechar()
        else:
            mostrar(estado["i"] + 1)

    def anterior(*_):
        if estado["i"] > 0:
            mostrar(estado["i"] - 1)

    btn_prox = ttk.Button(rod, text="Próximo ▶", style="Accent.TButton", command=proximo)
    btn_prox.pack(side="right")
    btn_ant = ttk.Button(rod, text="◀ Anterior", command=anterior)
    btn_ant.pack(side="right", padx=6)
    ttk.Button(rod, text="Pular tutorial", command=fechar).pack(side="right", padx=(0, 10))
    win.bind("<Right>", proximo)
    win.bind("<Return>", proximo)
    win.bind("<Left>", anterior)
    win.bind("<Escape>", fechar)
    win.protocol("WM_DELETE_WINDOW", fechar)
    mostrar(0)
    win.update_idletasks()
    try:                                       # canto inferior direito da janela do programa: não cobre o que está sendo explicado
        w, h = max(win.winfo_reqwidth(), larg), max(win.winfo_reqheight(), alt)
        x = master.winfo_rootx() + master.winfo_width() - w - esc(24)
        y = master.winfo_rooty() + master.winfo_height() - h - esc(64)
        x = max(0, min(x, win.winfo_screenwidth() - w))
        y = max(0, min(y, win.winfo_screenheight() - h - esc(48)))
        win.geometry(f"{w}x{h}+{x}+{y}")
    except Exception:
        pass
    win.lift()
    win.focus_force()
    return win


class Fluxo(ttk.Frame):
    """Quadro que quebra os filhos em mais de uma linha quando falta largura: nenhum botão fica cortado em janela estreita
    ou com zoom alto. Crie os filhos com este quadro como pai e registre com add(widget, padx=(esq, dir))."""

    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        self._itens = []
        self._sig = None
        self._agendado = None
        self.bind("<Configure>", lambda e: self._agendar())

    def add(self, w, padx=(0, 4)):
        if isinstance(padx, int):
            padx = (padx, padx)
        w.place(x=0, y=0)
        self._itens.append((w, esc(padx[0]), esc(padx[1])))
        w.bind("<Configure>", lambda e: self._agendar(), add="+")
        self._agendar()
        return w

    def _agendar(self):
        if self._agendado is None:
            try:
                self._agendado = self.after_idle(self._refluir)
            except tk.TclError:
                pass

    def _refluir(self):
        self._agendado = None
        try:
            larg = self.winfo_width()
            if larg <= 1 or not self._itens:
                return
            linhas, x = [[]], 0
            for w, pe, pd in self._itens:
                rw = w.winfo_reqwidth()
                if linhas[-1] and x + pe + rw > larg:
                    linhas.append([])
                    x = 0
                linhas[-1].append((w, x + pe))
                x += pe + rw + pd
            pos, y = [], 0
            for lin in linhas:
                alt = max(w.winfo_reqheight() for w, _x in lin)
                for w, px in lin:
                    pos.append((w, px, y + (alt - w.winfo_reqheight()) // 2))
                y += alt + esc(2)
            total = max(0, y - esc(2))
            sig = tuple((str(w), px, py) for w, px, py in pos) + (total,)
            if sig == self._sig:
                return
            self._sig = sig
            for w, px, py in pos:
                w.place(x=px, y=py)
            if int(self.cget("height") or 0) != total:
                self.configure(height=total)
        except tk.TclError:
            pass


def mudar_zoom_e_reiniciar(janela, novo, antes=None, pode=None):
    """Atalho (Ctrl +, Ctrl −, botões A− A+): grava o zoom e reabre o programa."""
    if novo == zoom_usuario():
        return
    if pode and not pode():
        return
    if not definir_zoom(novo):
        messagebox.showerror("Tamanho", "Não consegui gravar o tamanho.", parent=janela)
        return
    reiniciar_programa(janela, antes)


def _desenhar_previa(cv, P, largura=168, altura=112):
    """Miniatura de como o programa fica com a paleta P (menu lateral, cartão, botão de destaque)."""
    cv.delete("all")
    cv.create_rectangle(0, 0, largura, altura, fill=P["fundo"], outline="")
    cv.create_rectangle(0, 0, 44, altura, fill=P["nav"], outline="")
    cv.create_rectangle(6, 10, 34, 15, fill=P["nav_marca"], outline="")
    for k, y in enumerate((26, 40, 54, 68)):
        if k == 1:
            cv.create_rectangle(3, y - 6, 41, y + 8, fill=P["nav_ativo"], outline="")
            cv.create_rectangle(8, y, 32, y + 3, fill=P["nav_ativo_txt"], outline="")
        else:
            cv.create_rectangle(8, y, 8 + (24 if k != 3 else 18), y + 3, fill=P["nav_texto"], outline="")
    cv.create_rectangle(54, 10, largura - 10, 22, fill=P["cartao"], outline=P["borda"])
    cv.create_rectangle(58, 14, 100, 18, fill=P["texto"], outline="")
    cv.create_rectangle(54, 30, largura - 10, 82, fill=P["cartao"], outline=P["borda"])
    cv.create_rectangle(60, 38, 98, 42, fill=P["titulo_sec"], outline="")
    cv.create_rectangle(60, 49, largura - 18, 61, fill=P["campo"], outline=P["borda"])
    cv.create_rectangle(64, 53, 110, 57, fill=P["suave"], outline="")
    cv.create_rectangle(60, 68, 96, 78, fill=P["botao"], outline=P["borda"])
    cv.create_rectangle(102, 68, 144, 78, fill=P["acento"], outline="")
    cv.create_rectangle(54, 90, largura - 10, altura - 6, fill=P["log_bg"], outline="")
    cv.create_rectangle(60, 95, 96, 98, fill=P["log_ok"], outline="")
    cv.create_rectangle(60, 101, 120, 104, fill=P["log_fg"], outline="")


def dialogo_visual(master, antes_de_reiniciar=None, pode_reiniciar=None):
    """Janela para escolher entre os visuais (com pré-visualização). Ao aplicar, grava a escolha e reinicia o programa."""
    win = tk.Toplevel(master)
    win.title("Visual do programa")
    win.transient(master)
    win.configure(bg=PALETA["fundo"])
    win.resizable(False, False)
    ttk.Label(win, text="Escolha o visual", style="Titulo.TLabel").pack(anchor="w", padx=20, pady=(16, 0))
    ttk.Label(win, text="Vale para todos os programas deste computador. O programa reinicia para aplicar (as configurações são salvas antes).",
              style="Sub.TLabel").pack(anchor="w", padx=20, pady=(0, 10))
    escolha = tk.StringVar(value=TEMA_ID)
    fila = ttk.Frame(win)
    fila.pack(padx=14, pady=4)
    molduras = {}
    larg_prev, alt_prev = esc(138), esc(92)
    larg_cartao = larg_prev + 12 + 14 + 2
    colunas = max(2, min(6, (win.winfo_screenwidth() - 60) // larg_cartao))     # quebra em linhas se a tela for estreita
    var_desc = tk.StringVar()

    def _marcar(*_):
        for tid, mold in molduras.items():
            ativo = escolha.get() == tid
            mold.configure(highlightbackground=PALETA["acento"] if ativo else PALETA["borda"], highlightthickness=3 if ativo else 1)
        var_desc.set(PALETAS[escolha.get()]["nome"] + " — " + PALETAS[escolha.get()]["desc"])

    for pos, tid in enumerate(ORDEM_TEMAS):
        P = PALETAS[tid]
        mold = tk.Frame(fila, bg=PALETA["cartao"], highlightthickness=1, highlightbackground=PALETA["borda"], cursor="hand2")
        mold.grid(row=pos // colunas, column=pos % colunas, padx=6, pady=5, sticky="n")
        molduras[tid] = mold
        cv = tk.Canvas(mold, width=larg_prev, height=alt_prev, highlightthickness=0, bg=PALETA["cartao"])
        cv.pack(padx=6, pady=(6, 3))
        _desenhar_previa(cv, P)
        fator = larg_prev / 168.0
        if abs(fator - 1.0) > 0.01:
            cv.scale("all", 0, 0, fator, fator)
        rot = tk.Label(mold, text=P["nome"] + ("  ✔ em uso" if tid == TEMA_ID else ""), bg=PALETA["cartao"], fg=PALETA["texto"],
                       font=(FONTE, 9, "bold"), cursor="hand2")
        rot.pack(anchor="w", padx=8, pady=(0, 7))
        for w in (mold, cv, rot):
            w.bind("<Button-1>", lambda e, t_=tid: (escolha.set(t_), _marcar()))
        mold.bind("<Double-Button-1>", lambda e: aplicar())
    ttk.Label(win, textvariable=var_desc, style="Sub.TLabel", wraplength=esc(860), justify="left").pack(anchor="w", padx=20, pady=(2, 0))
    _marcar()

    # tamanho (zoom) do programa
    zoom_var = tk.StringVar(value=f"{zoom_usuario()}%")
    linha_z = ttk.Frame(win)
    linha_z.pack(fill="x", padx=20, pady=(12, 0))
    ttk.Label(linha_z, text="Tamanho do programa (zoom):", style="Titulo.TLabel", font=(FONTE, 10, "bold")).pack(side="left")
    for z in ZOOMS:
        ttk.Radiobutton(linha_z, text=f"{z}%", value=f"{z}%", variable=zoom_var).pack(side="left", padx=(12, 0))
    ttk.Label(win, text="75% mostra mais coisas na tela; 125% e 150% deixam tudo maior e mais fácil de ler. Atalhos no Central: Ctrl + / Ctrl − / Ctrl 0.",
              style="Sub.TLabel", wraplength=esc(860), justify="left").pack(anchor="w", padx=20, pady=(2, 0))

    def aplicar():
        novo = escolha.get()
        try:
            novo_zoom = int(zoom_var.get().rstrip("%"))
        except ValueError:
            novo_zoom = zoom_usuario()
        if novo == TEMA_ID and novo_zoom == zoom_usuario():
            win.destroy()
            return
        if pode_reiniciar and not pode_reiniciar():
            return
        if novo != TEMA_ID and not definir_tema(novo):
            messagebox.showerror("Visual", "Não consegui gravar a escolha.", parent=win)
            return
        if novo_zoom != zoom_usuario() and not definir_zoom(novo_zoom):
            messagebox.showerror("Visual", "Não consegui gravar o tamanho.", parent=win)
            return
        win.destroy()
        reiniciar_programa(master, antes_de_reiniciar)

    rod = ttk.Frame(win)
    rod.pack(fill="x", padx=20, pady=(8, 16))
    b = ttk.Button(rod, text="Aplicar e reiniciar", style="Accent.TButton", command=aplicar)
    b.pack(side="right")
    ttk.Button(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=8)
    win.bind("<Escape>", lambda e: win.destroy())
    win.bind("<Return>", lambda e: aplicar())
    win.update_idletasks()
    try:
        x = master.winfo_rootx() + max(0, (master.winfo_width() - win.winfo_width()) // 2)
        y = master.winfo_rooty() + max(0, (master.winfo_height() - win.winfo_height()) // 3)
        x = max(0, min(x, win.winfo_screenwidth() - win.winfo_width()))
        y = max(0, min(y, win.winfo_screenheight() - win.winfo_height() - 40))
        win.geometry(f"+{x}+{y}")
    except Exception:
        pass
    win.grab_set()
    return win


# ──────────────────────────────────────────────────────────────────────────────
#  TOOLTIP + ABA BASE (rolagem, log colorido, progresso, cancelar, desfazer)
# ──────────────────────────────────────────────────────────────────────────────
class Tooltip:
    def __init__(self, widget, texto):
        self.widget, self.texto, self.janela = widget, texto, None
        widget.bind("<Enter>", self._mostrar)
        widget.bind("<Leave>", self._esconder)

    def _mostrar(self, _e=None):
        if self.janela or not self.texto:
            return
        x = self.widget.winfo_rootx() + 16
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        self.janela = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        tk.Label(tw, text=self.texto, justify="left", background=PALETA["tip_bg"], foreground=PALETA["tip_fg"], relief="solid",
                 borderwidth=1, font=(FONTE, 9), wraplength=esc(420), padx=8, pady=5).pack()

    def _esconder(self, _e=None):
        if self.janela:
            self.janela.destroy()
            self.janela = None


class AbaBase(RegistroMixin, ttk.Frame):
    """Base das ferramentas. Subclasses constroem os widgets dentro de self._conteudo,
    implementam _processar() e obter_config(), e chamam self._iniciar_thread()."""

    ARQUIVOS_IGNORADOS = ()      # arquivos de config/log que o desfazer não deve tocar
    USAR_DIARIO = True           # False: a aba tem mecanismo próprio de desfazer

    _TAGS_LOG = (("✓", "ok"), ("✔", "ok"), ("✅", "ok"), ("✨", "fim"), ("❌", "erro"), ("⛔", "erro"),
                 ("⚠", "aviso"), ("📊", "info"), ("📄", "info"), ("📂", "info"), ("🔎", "info"),
                 ("🔍", "info"), ("⏳", "info"), ("ℹ", "info"), ("📋", "info"), ("📝", "info"))

    def __init__(self, parent):
        super().__init__(parent)
        self.pad = {"padx": 10, "pady": 5}
        self._cancelar = threading.Event()
        self._executando = False
        self._diario = (Diario(type(self).__name__, ignorar=tuple(self.ARQUIVOS_IGNORADOS))
                        if (Diario and self.USAR_DIARIO) else None)

        canvas = tk.Canvas(self, highlightthickness=0, bg=COR_FUNDO)
        sb = ttk.Scrollbar(self, orient="vertical", command=canvas.yview)
        self._conteudo = ttk.Frame(canvas)
        self._conteudo.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        win = canvas.create_window((0, 0), window=self._conteudo, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(win, width=e.width))
        rolagem_da_roda(canvas)

    def _tooltip(self, w, texto):
        Tooltip(w, texto)
        return w

    def _criar_linha_selecao(self, master, label, var, row, arquivo=False):
        ttk.Label(master, text=label).grid(row=row, column=0, sticky="w", **self.pad)
        ttk.Entry(master, textvariable=var, width=60).grid(row=row, column=1, sticky="ew", **self.pad)

        def _escolher():
            ini = var.get().strip()
            ini = (os.path.dirname(ini) if arquivo else ini) if ini else ""
            ini = ini if os.path.isdir(ini) else None
            novo = (filedialog.askopenfilename(initialdir=ini) if arquivo
                    else filedialog.askdirectory(initialdir=ini))
            if novo:
                var.set(novo)
        ttk.Button(master, text="…", width=3, command=_escolher).grid(row=row, column=2, **self.pad)
        master.columnconfigure(1, weight=1)

    # ── log / status ─────────────────────────────────────────────────────────
    def _criar_area_log(self, height=10, expand=False):
        parent = self._conteudo
        barra = ttk.Frame(parent)
        barra.pack(fill="x", padx=10)
        self.lbl_status = ttk.Label(barra, text="", style="Suave.TLabel")
        self.lbl_status.pack(side="left")
        self.btn_cancelar = ttk.Button(barra, text="⏹ Cancelar", command=self._pedir_cancelamento,
                                       state="disabled")
        self.btn_cancelar.pack(side="right", padx=2)
        self.btn_abrir_destino = ttk.Button(barra, text="📂 Abrir Pasta de Destino",
                                            command=self._abrir_pasta_destino)
        self.btn_abrir_destino.pack(side="right", padx=2)
        self.btn_desfazer = ttk.Button(barra, text="↩ Desfazer", command=self._desfazer,
                                       state="disabled", style="Perigo.TButton")
        if self._diario:
            self.btn_desfazer.pack(side="right", padx=2)
            self._tooltip(self.btn_desfazer,
                          "Desfaz a última execução desta ferramenta: apaga os arquivos criados, "
                          "devolve os renomeados/movidos e restaura os sobrescritos ou apagados.")
        ttk.Button(barra, text="🧹 Limpar", command=self._limpar_log).pack(side="right", padx=2)
        if cpdf_logs:
            btn_logs = ttk.Button(barra, text="📜 Logs", command=lambda: cpdf_logs.abrir_visor(self.winfo_toplevel()))
            btn_logs.pack(side="right", padx=2)
            self._tooltip(btn_logs, "Mostra o log das últimas 3 operações deste programa (ficam em arquivo, na pasta 'logs').")
        self.progresso = ttk.Progressbar(parent, mode="indeterminate", length=200)
        self.log_box = scrolledtext.ScrolledText(
            parent, height=height, state="disabled", bg=PALETA["log_bg"], fg=PALETA["log_fg"],
            font=("Consolas", 9), relief="flat", padx=8, pady=6, insertbackground=PALETA["log_fg"],
            highlightthickness=1, highlightbackground=PALETA["borda"], highlightcolor=PALETA["borda"])
        for tag, cor in (("ok", PALETA["log_ok"]), ("erro", PALETA["log_erro"]), ("aviso", PALETA["log_aviso"]),
                         ("info", PALETA["log_info"])):
            self.log_box.tag_configure(tag, foreground=cor)
        self.log_box.tag_configure("fim", foreground=PALETA["log_ok"], font=("Consolas", 9, "bold"))
        self.log_box.pack(fill="x", padx=10, pady=(5, 15))

    def _limpar_log(self):
        self.log_box.config(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.config(state="disabled")

    def _log(self, msg):
        self._reg_escrever(msg)                  # também vai para o arquivo de log da operação em andamento

        def _do():
            texto = str(msg)
            marca = texto.lstrip()[:1]
            tag = next((t for s, t in self._TAGS_LOG if marca == s[0]), None)
            self.log_box.config(state="normal")
            if tag:
                self.log_box.insert("end", texto + "\n", tag)
            else:
                self.log_box.insert("end", texto + "\n")
            self.log_box.see("end")
            self.log_box.config(state="disabled")
        try:
            self.log_box.after(0, _do)
        except Exception:
            pass

    def _set_status(self, texto):
        try:
            self.lbl_status.after(0, lambda: self.lbl_status.config(text=texto))
        except Exception:
            pass

    def _pedir_cancelamento(self):
        self._cancelar.set()
        self._set_status("Cancelando…")

    def _cancelado(self):
        return self._cancelar.is_set()

    def _pasta_destino_atual(self):
        for attr in ("var_pasta_abrir", "var_destino", "var_saida", "var_dest", "var_path2"):
            var = getattr(self, attr, None)
            if var is not None:
                try:
                    return var.get().strip()
                except Exception:
                    pass
        return ""

    def _abrir_pasta_destino(self):
        pasta = self._pasta_destino_atual()
        if not pasta or not os.path.isdir(pasta):
            messagebox.showinfo("Central", "Pasta de destino não definida ou inexistente.")
            return
        try:
            os.startfile(pasta)
        except Exception as e:
            messagebox.showerror("Central", f"Não foi possível abrir a pasta:\n{e}")

    # ── desfazer ─────────────────────────────────────────────────────────────
    def _atualizar_desfazer(self):
        try:
            tem = bool(self._diario and self._diario.tem_o_que_desfazer())
            self.btn_desfazer.config(state="normal" if tem else "disabled")
            if tem:
                self._log(f"↩ Pode ser desfeito: {self._diario.resumo()}")
        except Exception:
            pass

    def _desfazer(self):
        if not self._diario or not self._diario.tem_o_que_desfazer():
            messagebox.showinfo("Desfazer", "Não há nada para desfazer nesta ferramenta.")
            return
        if self._executando:
            messagebox.showinfo("Desfazer", "Aguarde o término do processamento.")
            return
        if not messagebox.askyesno(
                "Desfazer última execução",
                f"Desfazer a última execução?\n\n{self._diario.resumo()}\n\n"
                "Arquivos criados serão apagados e os demais voltarão ao estado anterior."):
            return
        self._log("\n↩ Desfazendo…")
        for linha in self._diario.desfazer().splitlines():
            self._log(("✔ " if linha[:1].isdigit() and "desfeita" in linha else "") + linha)
        self.btn_desfazer.config(state="disabled")
        self._set_status("↩ Execução desfeita")

    # ── execução em segundo plano ────────────────────────────────────────────
    def _iniciar_thread(self):
        if self._executando:
            return
        self._cancelar.clear()
        self._executando = True
        try:
            self.btn_cancelar.config(state="normal")
        except Exception:
            pass
        self._set_status("Processando…")
        try:
            self.progresso.pack(fill="x", padx=10, pady=(4, 0), before=self.log_box)
            self.progresso.start(12)
        except Exception:
            pass
        inicio = time.time()
        self._reg_iniciar(type(self).__name__)

        def _rodar():
            status = "concluído"
            try:
                if self._diario:
                    with self._diario.registrar():
                        self._processar()
                else:
                    self._processar()
                if self._cancelar.is_set():
                    status = "cancelado"
            except Exception as e:                 # antes o erro sumia (a thread morria em silêncio)
                status = "ERRO: " + str(e)
                self._reg_erro()
                self._log(f"❌ Erro inesperado: {e}  (detalhes em 📜 Logs)")
            finally:
                dur = time.time() - inicio
                self._executando = False
                self._reg_fim(status)

                def _fim():
                    self._atualizar_desfazer()
                    try:
                        self.btn_cancelar.config(state="disabled")
                        self.progresso.stop()
                        self.progresso.pack_forget()
                    except Exception:
                        pass
                    msg = "⏹ Cancelado" if self._cancelar.is_set() else "✅ Concluído"
                    try:
                        self.lbl_status.config(text=f"{msg} em {dur:.0f}s")
                    except Exception:
                        pass
                try:
                    self.after(0, _fim)
                except Exception:
                    pass

        threading.Thread(target=_rodar, daemon=True).start()


# ──────────────────────────────────────────────────────────────────────────────
#  AJUDA RECOLHÍVEL — mesmo estilo do "Como usar": uma regra por linha, com a
#  sintaxe à esquerda e a explicação ao lado. Pode ser ocultada pelo título.
# ──────────────────────────────────────────────────────────────────────────────
class AjudaRecolhivel(tk.Frame):
    def __init__(self, parent, titulo, itens, nota="", aberto=True, bg=None):
        super().__init__(parent, bg=bg or COR_FUNDO)
        self.titulo, self.aberto = titulo, bool(aberto)
        self.cab = tk.Label(self, text="", fg=COR_ACENTO_ESC, bg=bg or COR_FUNDO,
                            font=(FONTE, 9, "bold"), cursor="hand2", anchor="w")
        self.cab.pack(fill="x")
        self.cab.bind("<Button-1>", lambda e: self.alternar())

        self.card = tk.Frame(self, bg=COR_AJUDA_BG, highlightthickness=1, highlightbackground=COR_AJUDA_BORDA)
        self._explicacoes = []
        for i, (sintaxe, explicacao) in enumerate(itens):
            tk.Label(self.card, text=sintaxe, bg=COR_AJUDA_BG, fg=COR_AJUDA_TXT, font=("Consolas", 9, "bold"),
                     anchor="nw", justify="left").grid(row=i, column=0, sticky="nw", padx=(12, 8), pady=(6 if i == 0 else 2, 2))
            tk.Label(self.card, text="→", bg=COR_AJUDA_BG, fg=COR_TEXTO_SUAVE, font=(FONTE, 9),
                     anchor="nw").grid(row=i, column=1, sticky="nw", pady=(6 if i == 0 else 2, 2))
            lbl = tk.Label(self.card, text=explicacao, bg=COR_AJUDA_BG, fg=COR_TEXTO, font=(FONTE, 9),
                           anchor="nw", justify="left", wraplength=esc(480))
            lbl.grid(row=i, column=2, sticky="nw", padx=(8, 12), pady=(6 if i == 0 else 2, 2))
            self._explicacoes.append(lbl)
        if nota:
            tk.Label(self.card, text=nota, bg=COR_AJUDA_BG, fg=COR_TEXTO_SUAVE, font=(FONTE, 8, "italic"),
                     anchor="w", justify="left", wraplength=esc(700)).grid(
                row=len(itens), column=0, columnspan=3, sticky="w", padx=12, pady=(4, 8))
        self.card.columnconfigure(2, weight=1)
        self.card.bind("<Configure>", self._ajustar)
        self._atualizar()

    def _ajustar(self, e):
        # a explicação ocupa o que sobra ao lado da sintaxe
        largura = max(240, e.width - self.card.grid_bbox(0, 0)[2] - 60)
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


# ──────────────────────────────────────────────────────────────────────────────
#  JANELA CENTRAL — casca visual compartilhada (menu lateral + cabeçalho +
#  "Como usar" + planilha global + rodapé). Subclasses definem:
#      TITULO, SUBTITULO, ARQUIVO_CONFIG, MENU, COMO_USAR
#      criar_abas()  -> {chave: aba}   (abas criadas dentro de self.area)
#  Cada aba precisa de obter_config(); se tiver `btn_executar`, ele ganha o
#  estilo de destaque.
# ──────────────────────────────────────────────────────────────────────────────
class JanelaCentral(tk.Tk):
    TITULO = "Central"
    SUBTITULO = ""
    ARQUIVO_CONFIG = "CONFIGURACAO.json"
    GEOMETRIA = "1180x800"
    MENU = []          # [(categoria, [(chave, rotulo, icone, descricao)])]
    COMO_USAR = {}     # {chave: [passos]}
    CHAVE_PLANILHA = "planilha_funcionarios"
    ICONE = ""         # nome do .ico (pasta 'icones') — janela e barra de tarefas
    APP_ID = ""        # id do aplicativo no Windows (separa o ícone do 'python')
    NOME_PROGRAMA = ""  # nome usado nos logs e na atualização (igual ao do versoes.json)
    VERSAO = ""         # "AAAA.MM.DD"

    def __init__(self):
        definir_app_id(self.APP_ID)
        super().__init__()
        self.title(self.TITULO + (f"   ·   v{self.VERSAO}" if self.VERSAO else ""))
        aplicar_icone(self, self.ICONE)
        self.config_data = self.carregar_config()
        _l, _a = (int(v) for v in self.GEOMETRIA.split("x"))
        self.geometry(self.config_data.get("geometria", tam_janela(self, _l, _a)))
        self.minsize(*caber(self, 980, 680))
        self.style = aplicar_tema(self)

        self.var_planilha_global = tk.StringVar(value=self.config_data.get(self.CHAVE_PLANILHA, ""))
        if caminhos:
            caminhos.vincular(self.var_planilha_global, "planilha_funcionarios")   # planilha única para todos os programas
        self._recolhidas = set(self.config_data.get("categorias_recolhidas", []))
        self._ativa = None
        self._nav_itens = {}
        self._como_aberto = bool(self.config_data.get("como_usar_aberto", True))

        self._montar_estrutura()
        self.abas = self.criar_abas()
        self._meta = {}
        for _cat, itens in self.MENU:
            for chave, rotulo, icone, desc in itens:
                self._meta[chave] = (rotulo, icone, desc)
                btn = getattr(self.abas.get(chave), "btn_executar", None)
                if btn is not None:
                    try:
                        btn.configure(style="Accent.TButton")
                    except Exception:
                        pass
        self._montar_menu()
        self.var_planilha_global.trace_add("write", lambda *_: self._atualizar_status_planilha())
        self._atualizar_status_planilha()

        self.bind_all("<Control-s>", lambda e: self.btn_salvar_clicado())
        self.protocol("WM_DELETE_WINDOW", self.ao_fechar)

        inicial = self.config_data.get("ultima_ferramenta")
        self.mostrar(inicial if inicial in self.abas else next(iter(self.abas)))
        if cpdf_versao and self.NOME_PROGRAMA and self.VERSAO:      # avisa se há versão mais nova (sem travar a tela)
            cpdf_versao.verificar_em_segundo_plano(self, self.NOME_PROGRAMA, self.VERSAO, self._avisar_nova_versao)

    def _abrir_sobre(self):
        cpdf_versao.dialogo_sobre(self, self.NOME_PROGRAMA or self.TITULO, self.VERSAO, os.getcwd())

    def _avisar_nova_versao(self, r):
        self.lbl_atualizacao.config(text=f"⬆ Nova versão {r['nova']} disponível — clique aqui")
        self.lbl_atualizacao.bind("<Button-1>", lambda e: self._abrir_sobre())

    def criar_abas(self) -> dict:
        raise NotImplementedError

    def _abrir_visual(self):
        """Janela dos visuais; aplicar reinicia o programa (salvando antes as configurações)."""
        salvar = getattr(self, "salvar_todas_configuracoes", None) or getattr(self, "_salvar_config", None)
        dialogo_visual(self, antes_de_reiniciar=salvar)

    # ── estrutura ────────────────────────────────────────────────────────────
    def _montar_estrutura(self):
        self.nav = tk.Frame(self, bg=COR_NAV, width=esc(230))
        self.nav.pack(side="left", fill="y")
        self.nav.pack_propagate(False)
        tk.Label(self.nav, text=self.TITULO.split("—")[0].strip(), bg=COR_NAV, fg=COR_NAV_MARCA,
                 font=(FONTE, 14, "bold"), anchor="w", wraplength=esc(200), justify="left"
                 ).pack(fill="x", padx=16, pady=(16, 0))
        tk.Label(self.nav, text=self.SUBTITULO, bg=COR_NAV, fg=COR_NAV_TITULO,
                 font=(FONTE, 9), anchor="w").pack(fill="x", padx=16, pady=(0, 10))
        self.menu_frame = tk.Frame(self.nav, bg=COR_NAV)
        self.menu_frame.pack(fill="both", expand=True)
        tk.Label(self.nav, text="Ctrl+S salva as configurações", bg=COR_NAV, fg=COR_NAV_TITULO,
                 font=(FONTE, 8)).pack(side="bottom", pady=8)

        direita = ttk.Frame(self)
        direita.pack(side="left", fill="both", expand=True)

        barra = ttk.Frame(direita)
        barra.pack(fill="x", padx=16, pady=(12, 0))
        ttk.Label(barra, text="Planilha de clientes/funcionários — opcional (para buscar por RE ou nome):",
                  style="Suave.TLabel").pack(side="left")
        self.lbl_planilha_ok = ttk.Label(barra, text="")
        self.lbl_planilha_ok.pack(side="right")
        linha = ttk.Frame(direita)
        linha.pack(fill="x", padx=16, pady=(2, 4))
        ttk.Entry(linha, textvariable=self.var_planilha_global).pack(side="left", fill="x", expand=True)
        ttk.Button(linha, text="Procurar…", style="Barra.TButton", command=self._escolher_planilha).pack(side="left", padx=(6, 0))
        ttk.Button(linha, text="Abrir", style="Barra.TButton", command=self._abrir_planilha).pack(side="left", padx=(6, 0))
        ttk.Button(linha, text="Criar nova", style="Barra.TButton", command=self._criar_planilha_nova).pack(side="left", padx=(6, 0))
        acoes = Fluxo(direita)
        acoes.pack(fill="x", padx=16, pady=(0, 8))
        if caminhos:
            acoes.add(ttk.Button(acoes, text="⚙ Caminhos", style="Barra.TButton", command=lambda: caminhos.dialogo(self)))
        acoes.add(ttk.Button(acoes, text="🎨 Visual", style="Barra.TButton", command=self._abrir_visual))
        if cpdf_versao and self.VERSAO:
            acoes.add(ttk.Button(acoes, text=f"ℹ Versão {self.VERSAO}", style="Barra.TButton", command=self._abrir_sobre))
        ttk.Separator(direita).pack(fill="x", padx=16)

        self.cab = ttk.Frame(direita)
        self.cab.pack(fill="x", padx=16, pady=(10, 4))
        self.lbl_titulo = ttk.Label(self.cab, text="", style="Titulo.TLabel")
        self.lbl_titulo.pack(anchor="w")
        self.lbl_desc = ttk.Label(self.cab, text="", style="Sub.TLabel", wraplength=esc(800), justify="left")
        self.lbl_desc.pack(anchor="w")
        self.btn_como = tk.Label(self.cab, text="", fg=COR_ACENTO_ESC, bg=COR_FUNDO,
                                 font=(FONTE, 9, "bold"), cursor="hand2")
        self.btn_como.pack(anchor="w", pady=(6, 0))
        self.btn_como.bind("<Button-1>", lambda e: self._alternar_como())
        self.card_como = tk.Frame(self.cab, bg=COR_AJUDA_BG, highlightthickness=1,
                                  highlightbackground=COR_AJUDA_BORDA)
        self.lbl_como = tk.Label(self.card_como, text="", bg=COR_AJUDA_BG, fg=COR_TEXTO, justify="left",
                                 anchor="w", font=(FONTE, 9), wraplength=esc(780))
        self.lbl_como.pack(fill="x", padx=12, pady=8)

        rodape = ttk.Frame(direita)
        rodape.pack(side="bottom", fill="x", padx=16, pady=(4, 10))
        self.lbl_rodape = ttk.Label(rodape, text="As configurações também são salvas ao fechar o programa.",
                                    style="Suave.TLabel")
        self.lbl_rodape.pack(side="left")
        self.lbl_atualizacao = tk.Label(rodape, text="", fg=COR_AVISO, bg=COR_FUNDO, cursor="hand2",
                                        font=(FONTE, 9, "bold"))
        self.lbl_atualizacao.pack(side="left", padx=14)
        self.btn_salvar = ttk.Button(rodape, text="💾 Salvar configurações", command=self.btn_salvar_clicado)
        self.btn_salvar.pack(side="right")

        self.area = ttk.Frame(direita)
        self.area.pack(fill="both", expand=True, padx=8)

    # ── menu ─────────────────────────────────────────────────────────────────
    def _montar_menu(self):
        for w in self.menu_frame.winfo_children():
            w.destroy()
        self._nav_itens.clear()
        for cat, itens in self.MENU:
            recolhida = cat in self._recolhidas
            cab = tk.Label(self.menu_frame, text=f"{'▸' if recolhida else '▾'}  {cat}", bg=COR_NAV,
                           fg=COR_NAV_TITULO, font=(FONTE, 8, "bold"), anchor="w", cursor="hand2")
            cab.pack(fill="x", padx=14, pady=(12, 2))
            cab.bind("<Button-1>", lambda e, c=cat: self._alternar_categoria(c))
            if recolhida:
                continue
            for chave, rotulo, icone, _d in itens:
                lin = tk.Frame(self.menu_frame, bg=COR_NAV, cursor="hand2")
                lin.pack(fill="x", padx=8, pady=1)
                lbl = tk.Label(lin, text=f"{icone}  {rotulo}", bg=COR_NAV, fg=COR_NAV_TEXTO,
                               font=(FONTE, 10), anchor="w", padx=10, pady=6, cursor="hand2")
                lbl.pack(fill="x")
                for w in (lin, lbl):
                    w.bind("<Button-1>", lambda e, k=chave: self.mostrar(k))
                    w.bind("<Enter>", lambda e, k=chave: self._hover(k, True))
                    w.bind("<Leave>", lambda e, k=chave: self._hover(k, False))
                self._nav_itens[chave] = (lin, lbl)
        self._destacar_ativa()

    def _hover(self, chave, entrou):
        if chave == self._ativa or chave not in self._nav_itens:
            return
        for w in self._nav_itens[chave]:
            w.configure(bg=COR_NAV_HOVER if entrou else COR_NAV)

    def _destacar_ativa(self):
        for chave, (lin, lbl) in self._nav_itens.items():
            ativo = chave == self._ativa
            cor = COR_NAV_ATIVO if ativo else COR_NAV
            lin.configure(bg=cor)
            lbl.configure(bg=cor, fg=COR_NAV_ATIVO_TXT if ativo else COR_NAV_TEXTO,
                          font=(FONTE, 10, "bold") if ativo else (FONTE, 10))

    def _alternar_categoria(self, cat):
        self._recolhidas.symmetric_difference_update({cat})
        self._montar_menu()

    def mostrar(self, chave):
        if chave not in self.abas:
            return
        if self._ativa in self.abas:
            self.abas[self._ativa].pack_forget()
        self._ativa = chave
        rotulo, icone, desc = self._meta[chave]
        self.lbl_titulo.config(text=f"{icone}  {rotulo}")
        self.lbl_desc.config(text=desc)
        passos = self.COMO_USAR.get(chave, [])
        self.lbl_como.config(text="\n".join(f"{i}.  {p}" for i, p in enumerate(passos, 1)))
        self._atualizar_como(bool(passos))
        self.abas[chave].pack(fill="both", expand=True)
        self._destacar_ativa()

    def _alternar_como(self):
        self._como_aberto = not self._como_aberto
        self._atualizar_como(True)

    def _atualizar_como(self, tem_passos):
        if not tem_passos:
            self.btn_como.pack_forget()
            self.card_como.pack_forget()
            return
        self.btn_como.pack(anchor="w", pady=(6, 0))
        self.btn_como.config(text=("▾ Como usar" if self._como_aberto else "▸ Como usar"))
        if self._como_aberto:
            self.card_como.pack(fill="x", pady=(4, 2), after=self.btn_como)
        else:
            self.card_como.pack_forget()

    # ── planilha global ──────────────────────────────────────────────────────
    def _escolher_planilha(self):
        ini = os.path.dirname(self.var_planilha_global.get()) or None
        caminho = filedialog.askopenfilename(
            title="Planilha de funcionários", initialdir=ini,
            filetypes=[("Planilhas (Excel / CSV)", "*.xlsx *.xls *.xlsm *.csv"), ("Todos", "*.*")])
        if caminho:
            self.var_planilha_global.set(caminho)

    def _criar_planilha_nova(self):
        caminho = filedialog.asksaveasfilename(
            title="Criar planilha de clientes/funcionários", defaultextension=".xlsx",
            initialfile="clientes.xlsx", filetypes=[("Excel", "*.xlsx")])
        if not caminho:
            return
        try:
            criar_planilha_vazia(caminho)
        except Exception as e:
            messagebox.showerror("Planilha", f"Não foi possível criar:\n{e}")
            return
        self.var_planilha_global.set(caminho)
        messagebox.showinfo("Planilha", "Planilha criada com as colunas RE, NOME, CARGO e ENTRADA.\nPreencha-a no Excel.")

    def _abrir_planilha(self):
        caminho = self.var_planilha_global.get().strip()
        if caminho and os.path.isfile(caminho):
            try:
                os.startfile(caminho)
            except Exception as e:
                messagebox.showerror("Planilha", f"Não foi possível abrir:\n{e}")
        else:
            messagebox.showinfo("Planilha", "Planilha não definida ou inexistente.")

    def _atualizar_status_planilha(self):
        caminho = self.var_planilha_global.get().strip()
        if not caminho:
            self.lbl_planilha_ok.config(text="sem planilha (tudo bem, é opcional)", foreground=COR_AVISO)
        elif os.path.isfile(caminho):
            self.lbl_planilha_ok.config(text="✔ arquivo encontrado", foreground=COR_OK)
        else:
            self.lbl_planilha_ok.config(text="❌ arquivo não encontrado", foreground=COR_ERRO)

    # ── configuração ─────────────────────────────────────────────────────────
    def carregar_config(self) -> dict:
        semear_config(self.ARQUIVO_CONFIG)
        if os.path.exists(self.ARQUIVO_CONFIG):
            try:
                with open(self.ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception as e:
                print(f"Erro ao carregar configurações: {e}")
        return {}

    def salvar_todas_configuracoes(self) -> bool:
        dados = {
            self.CHAVE_PLANILHA: self.var_planilha_global.get(),
            "ultima_ferramenta": self._ativa,
            "categorias_recolhidas": sorted(self._recolhidas),
            "como_usar_aberto": self._como_aberto,
            "geometria": f"{self.winfo_width()}x{self.winfo_height()}",
        }
        for chave, aba in self.abas.items():
            try:
                dados[chave] = aba.obter_config()
            except Exception as e:
                print(f"Erro ao coletar configuração de {chave}: {e}")
                dados[chave] = self.config_data.get(chave, {})
        try:
            with open(self.ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
                json.dump(dados, f, indent=4, ensure_ascii=False)
        except Exception as e:
            print(f"Erro ao salvar configurações: {e}")
            return False
        return True

    def btn_salvar_clicado(self):
        if self.salvar_todas_configuracoes():
            self.lbl_rodape.config(text=f"✔ Configurações salvas às {time.strftime('%H:%M:%S')}.",
                                   foreground=COR_OK)
            self.after(4000, lambda: self.lbl_rodape.config(
                text="As configurações também são salvas ao fechar o programa.",
                foreground=COR_TEXTO_SUAVE))
        else:
            messagebox.showerror("Erro", f"Não foi possível gravar {self.ARQUIVO_CONFIG}.")

    def ao_fechar(self):
        self.salvar_todas_configuracoes()
        self.destroy()
