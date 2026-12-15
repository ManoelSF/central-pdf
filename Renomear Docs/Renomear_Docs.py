#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
╔══════════════════════════════════════════════════════════════╗
║      RENOMEAR DOCS  v20                  ║
║  • Checagem de colisão na rede vasculha QUALQUER subpasta   ║
║    (não só uma subpasta fixa chamada "LANÇADOS")            ║
║  • Corrige incompatibilidade com Python 3.14 / Tcl 9        ║
║    (trace() antigo não funciona mais — usa trace_add)       ║
║  • Checkbox pra ligar/desligar a cópia p/ pasta de rede     ║
║    sem precisar apagar o caminho configurado                ║
║  • NOVO: Checkbox para incluir ou não o RE no nome final    ║
║  • Reconhece nome mesmo sem rótulo "Nome:" e com pequenas   ║
║    variações de grafia (ex: SOUZA vs SOUSA na planilha)     ║
║  • Configuração do caminho do Poppler direto na tela        ║
║    (detecção automática + botão manual, igual o Tesseract)  ║
║  • Dar zoom + Reler OCR agora lê só a área ampliada na tela ║
║  • Move arquivo já processado p/ subpasta local             ║
║    (corrige duplicação/numeral errado na pasta de rede      ║
║    quando o programa roda de novo na mesma pasta)           ║
║  • Campo RE (registro) — prefixa o nome do arquivo final    ║
║    quando preenchido (lido da planilha ou digitado à mão)   ║
║  • OCR mostra o motivo exato quando não acha texto algum    ║
║  • OCR tenta modos alternativos se um deles não achar nada  ║
║    (corrige "nenhum texto legível" em tabelas/formulários)  ║
║  • Reconhece campos de RH (Cargo, Superior, Área…) após     ║
║    o rótulo "Nome:" na hora de extrair o nome do texto      ║
║  • Girar arquivo (imagem/PDF) e salvar a rotação escolhida  ║
║  • Zoom (roda do mouse ou botões) e arrastar (pan) na        ║
║    pré-visualização, para ler o nome com mais nitidez       ║
║  • Copiar para pasta de rede, com numeral romano em          ║
║    colisões de nome (considerando subpasta de já lançados)   ║
║  • Corrige Enter não selecionando após navegar com a seta   ║
║  • Corrige lista de sugestões que não aparecia (clipping)   ║
║  • Seta ↓ apenas navega — só confirma com Enter/clique      ║
║  • Sugestões flutuam sobre a tela (sem travar a digitação)  ║
║  • Extrai nome direto do rótulo "Nome:" / "Paciente:"       ║
║  • Comparação por partes do nome (tolera nome do meio)      ║
║  • Comparação de nomes ignora acentos (JOSE = JOSÉ)         ║
║  • Controle de precisão do OCR (Rápido/Padrão/Alta)         ║
║  • Botão para reler manualmente um documento com OCR        ║
║  • Detecção automática do Tesseract + configuração manual   ║
║  • Adicionar novos tipos de documento direto na tela        ║
║  • Configuração salva em config.json                        ║
╚══════════════════════════════════════════════════════════════╝

Para PDFs inline:
    Windows → poppler: https://github.com/oschwartz10612/poppler-windows
    Linux   → sudo apt install poppler-utils
    Mac     → brew install poppler

Tesseract OCR (motor de leitura de texto):
    Windows → https://github.com/UB-Mannheim/tesseract/wiki
    Linux   → sudo apt install tesseract-ocr tesseract-ocr-por
    Mac     → brew install tesseract tesseract-lang

Para girar arquivos PDF:
    pip install pypdf
"""

# >>> pasta de trabalho do programa + módulos compartilhados (_comum) >>>
import os as _os, sys as _sys
_os.chdir(_os.path.dirname(_os.path.abspath(__file__)))   # config/log relativos ficam ao lado do programa
_COMUM = _os.path.normpath(_os.path.join(_os.path.dirname(_os.path.abspath(__file__)), "..", "_comum"))
if _os.path.isdir(_COMUM) and _COMUM not in _sys.path:
    _sys.path.append(_COMUM)
# <<< pasta de trabalho / _comum <<<
import os, json, re, shutil, platform, subprocess, threading, unicodedata
from datetime import date, datetime
from difflib import SequenceMatcher
from functools import lru_cache
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from contextlib import nullcontext
try:
    from desfazer import Diario      # desfazer.py (mesma pasta)
except Exception:
    Diario = None

import atestados_nomes as AN       # rótulos de nome, nomes comuns e regras dos tipos
try:                       # arrastar e soltar arquivos do Explorer (não precisa instalar nada)
    import drop_nativo
except Exception:
    drop_nativo = None

try:                       # caminhos únicos, versão/atualização e log em arquivo (opcionais)
    import cpdf_caminhos as caminhos
    import cpdf_app
except Exception:
    caminhos = cpdf_app = None

NOME_PROGRAMA = "Renomear Docs"
VERSAO = "2026.11.13.1"        # AAAA.MM.DD (acrescente .2, .3... se houver mais de uma no dia)

# ── Sem "telas pretas piscando" ───────────────────────────────────────────────
# Cada chamada ao Tesseract/Poppler abre um processo; no Windows, sem console
# (pyw/pythonw), cada um faz uma janela preta piscar e ainda atrasa. Isto abre
# todos os subprocessos sem janela.
if platform.system() == "Windows":
    class _PopenSemJanela(subprocess.Popen):
        def __init__(self, *args, **kwargs):
            kwargs["creationflags"] = kwargs.get("creationflags", 0) | 0x08000000  # CREATE_NO_WINDOW
            super().__init__(*args, **kwargs)
    subprocess.Popen = _PopenSemJanela


# ── Ícone da janela e da barra de tarefas ─────────────────────────────────────
def _definir_app_id():
    """Separa o programa do 'python' no Windows (senão a barra de tarefas mostra o ícone do Python)."""
    if platform.system() != "Windows":
        return
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("CentralPDF.RenomearDocs")
    except Exception:
        pass


def _aplicar_icone(janela, nome_ico="renomear_docs.ico"):
    base = os.path.dirname(os.path.abspath(__file__))
    for cand in (os.path.join(base, "icones", nome_ico), os.path.join(base, nome_ico)):
        if os.path.isfile(cand):
            try:
                janela.iconbitmap(default=cand)
            except Exception:
                pass
            return cand
    return None


def _normalizar(texto: str) -> str:
    """
    Deixa o texto em maiúsculas e remove acentos, para comparar nomes
    independentemente de a planilha ou o OCR usarem acentuação ou não.
    Ex: 'José da Silva' e 'JOSE DA SILVA' viram ambos 'JOSE DA SILVA'.
    """
    if not texto:
        return ""
    texto = texto.upper()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return texto

# ── Dependências opcionais ────────────────────────────────────────────────────
try:
    from PIL import Image, ImageTk, ImageOps, ImageFilter
    PIL_OK = True
except ImportError:
    PIL_OK = False

try:
    import pandas as pd
    PANDAS_OK = True
except ImportError:
    PANDAS_OK = False

try:
    from pdf2image import convert_from_path
    PDF2IMG_OK = True
except ImportError:
    PDF2IMG_OK = False

try:
    import pdfplumber
    PDFPLUMBER_OK = True
except ImportError:
    PDFPLUMBER_OK = False

try:
    from pypdf import PdfReader, PdfWriter
    PYPDF_OK = True
except ImportError:
    try:
        from PyPDF2 import PdfReader, PdfWriter
        PYPDF_OK = True
    except ImportError:
        PYPDF_OK = False

TESSERACT_OK       = False
TESSERACT_CAMINHO  = ""
try:
    import pytesseract
    PYTESSERACT_OK = True
except ImportError:
    pytesseract    = None
    PYTESSERACT_OK = False


def _detectar_tesseract() -> str:
    exe = shutil.which("tesseract")
    if exe:
        return exe
    for c in (os.path.join(os.path.expanduser("~"), "Tesseract-OCR", "tesseract.exe"),
              os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Tesseract-OCR", "tesseract.exe"),
              r"C:\Program Files\Tesseract-OCR\tesseract.exe",
              r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"):
        if os.path.isfile(c):
            return c
    return ""


def _testar_tesseract(caminho: str = "") -> bool:
    global TESSERACT_OK, TESSERACT_CAMINHO
    if not PYTESSERACT_OK:
        TESSERACT_OK = False
        return False
    if caminho:
        pytesseract.pytesseract.tesseract_cmd = caminho
        TESSERACT_CAMINHO = caminho
    try:
        pytesseract.get_tesseract_version()
        TESSERACT_OK = True
    except Exception:
        TESSERACT_OK = False
    return TESSERACT_OK


# ── Poppler (necessário pelo pdf2image para converter PDF em imagem) ──────────
POPPLER_OK       = False   # True = encontramos os executáveis do Poppler
POPPLER_CAMINHO  = ""      # pasta "bin" do Poppler (vazio = procurar no PATH do sistema)

_POPPLER_EXE_NOME = "pdftoppm.exe" if platform.system() == "Windows" else "pdftoppm"


def _detectar_poppler() -> str:
    """Tenta achar a pasta 'bin' do Poppler sozinho. Retorna '' se não achar
    (nesse caso o pdf2image tenta usar o PATH do sistema, que já pode ter)."""
    # Poppler que acompanha o pacote (pasta 'poppler' ao lado do programa)
    aqui = os.path.dirname(os.path.abspath(__file__))
    for sub in (os.path.join("poppler", "Library", "bin"), os.path.join("poppler", "bin")):
        c = os.path.join(aqui, sub)
        if os.path.isfile(os.path.join(c, _POPPLER_EXE_NOME)):
            return c
    exe = shutil.which("pdftoppm")
    if exe:
        return str(Path(exe).parent)
    if platform.system() == "Windows":
        candidatos = [
            r"C:\poppler\Library\bin",
            r"C:\poppler\bin",
            r"C:\Program Files\poppler\Library\bin",
            r"C:\Program Files\poppler\bin",
        ]
        # Também tenta variações comuns tipo C:\poppler-24.02.0\Library\bin
        for base in (r"C:\\", r"C:\Program Files\\"):
            try:
                if os.path.isdir(base):
                    for nome in os.listdir(base):
                        if "poppler" in nome.lower():
                            for sub in (r"Library\bin", "bin"):
                                c = os.path.join(base, nome, sub)
                                if os.path.isfile(os.path.join(c, _POPPLER_EXE_NOME)):
                                    candidatos.append(c)
            except Exception:
                pass
        for c in candidatos:
            if os.path.isfile(os.path.join(c, _POPPLER_EXE_NOME)):
                return c
    return ""


def _testar_poppler(caminho: str = "") -> bool:
    """Verifica se a pasta informada (ou o PATH do sistema, se vazio) tem
    os executáveis do Poppler. Aceita tanto o caminho da pasta 'bin' quanto
    o caminho direto do pdftoppm.exe (nesse caso usa a pasta dele)."""
    global POPPLER_OK, POPPLER_CAMINHO
    alvo = caminho.strip()
    if alvo and os.path.isfile(alvo):
        alvo = str(Path(alvo).parent)   # usuário pode ter selecionado o .exe direto
    if alvo:
        POPPLER_OK = os.path.isfile(os.path.join(alvo, _POPPLER_EXE_NOME))
        if POPPLER_OK:
            POPPLER_CAMINHO = alvo
        return POPPLER_OK
    # Sem caminho informado — testa se está no PATH do sistema
    POPPLER_OK = bool(shutil.which("pdftoppm"))
    if POPPLER_OK:
        POPPLER_CAMINHO = ""
    return POPPLER_OK


# ── Numerais romanos (para colisão de nomes na pasta de rede) ─────────────────
_ROMAN_VALORES = [
    (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
    (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
    (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"),
]

def _int_para_romano(n: int) -> str:
    if n <= 0:
        return ""
    res = []
    for val, sym in _ROMAN_VALORES:
        while n >= val:
            res.append(sym)
            n -= val
    return "".join(res)

_ROMANO_RE = re.compile(r"^M{0,4}(CM|CD|D?C{0,3})(XC|XL|L?X{0,3})(IX|IV|V?I{0,3})$")

def _romano_valido(s: str) -> bool:
    return bool(s) and bool(_ROMANO_RE.match(s.upper()))

def _romano_para_int(s: str) -> int:
    vals = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
    total, prev = 0, 0
    for ch in reversed(s.upper()):
        v = vals.get(ch, 0)
        if v < prev:
            total -= v
        else:
            total += v
            prev = v
    return total

def _proximo_nome_com_numeral(pastas: list, base: str, ext: str) -> str:
    """
    Verifica arquivos existentes nas pastas informadas — e em QUALQUER
    subpasta delas, em qualquer nível, não só uma subpasta específica —
    e retorna o nome de arquivo final, aplicando numeral romano (II, III,
    IV…) se já existir um arquivo com a mesma base (nome + tipo) em
    qualquer lugar dentro delas.
    A primeira ocorrência não leva numeral; a partir da segunda, usa II, III...
    """
    pattern = re.compile(rf"^{re.escape(base)}(?:\s+([IVXLCDM]+))?$", re.IGNORECASE)
    max_num = 0
    for pasta in pastas:
        if not pasta or not os.path.isdir(pasta):
            continue
        try:
            for _raiz, _subdirs, arquivos in os.walk(pasta):
                for f in arquivos:
                    m = pattern.match(Path(f).stem)
                    if not m:
                        continue
                    numeral = m.group(1)
                    if not numeral:
                        max_num = max(max_num, 1)
                    elif _romano_valido(numeral):
                        max_num = max(max_num, _romano_para_int(numeral))
        except Exception:
            continue

    if max_num == 0:
        return f"{base}{ext}"
    return f"{base} {_int_para_romano(max_num + 1)}{ext}"


def _normalizar_data(texto: str) -> str:
    """Aceita 1/10/26, 01-10-2026, 01.10.2026 ou 01102026 e devolve 'DD.MM.AAAA'.
    Devolve '' se vazio e levanta ValueError se não for uma data válida."""
    t = (texto or "").strip()
    if not t:
        return ""
    if re.fullmatch(r"\d{8}", t):
        d, m, a = t[:2], t[2:4], t[4:]
    elif re.fullmatch(r"\d{6}", t):
        d, m, a = t[:2], t[2:4], t[4:]
    else:
        partes = re.split(r"[/\-.\s]+", t)
        if len(partes) != 3 or not all(p.isdigit() for p in partes):
            raise ValueError(t)
        d, m, a = partes
    if len(a) == 2:
        a = "20" + a
    dt = date(int(a), int(m), int(d))     # ValueError se inválida
    return dt.strftime("%d.%m.%Y")


# ── Constantes ────────────────────────────────────────────────────────────────
CONFIG_PATH = Path(__file__).parent / "config.json"
SUPPORTED   = {".jpg", ".jpeg", ".png", ".pdf"}
NOME_COL    = "NOME"
RE_COL_CANDIDATOS = ["RE", "REGISTRO", "REGISTROS", "NUMERO DE REGISTRO", "NUMERO DE REGISTROS", "NUMERO REGISTRO", "NO DE REGISTRO",
                     "N DE REGISTRO", "NR REGISTRO", "NUM REGISTRO", "N REGISTRO", "MATRICULA", "COD", "CODIGO"]


def _chave_coluna(titulo) -> str:
    """Título de coluna comparável: sem acento, maiúsculo, pontuação virando espaço ('Nº de Registro' -> 'NO DE REGISTRO')."""
    return re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9]+", " ", _normalizar(str(titulo)))).strip()


def _coluna_registro(df, base_cols=None):
    """A coluna com o número de registro (RE, matrícula, código…) da planilha, ou None."""
    mapa = {_chave_coluna(c): c for c in df.columns}
    for cand in RE_COL_CANDIDATOS:
        if cand in mapa:
            return mapa[cand]
    if base_cols is None:
        try:
            base_cols = caminhos.colunas_base(df)
        except Exception:
            base_cols = {}
    return base_cols.get("re")
DOC_TYPES   = ["ATESTADO", "DECLARAÇÃO", "DECLARAÇÃO ACOMPANHANTE"]
DOC_REGRAS  = dict(AN.REGRAS_PADRAO)          # tipo -> regra ("atestado or medico"): escolhe o tipo sozinho
ROTULOS_NOME = list(AN.ROTULOS_PADRAO)        # "Paciente:", "Nome:", "Pessoa:", "Name:"…
FRASES_NOME  = list(AN.FRASES_PADRAO)         # "Atesto que…", "Declaro que…"
_TESS_LANG  = "por+eng"

ZOOM_MIN     = 0.15
ZOOM_MAX     = 8.0
ZOOM_PASSO   = 1.25
ZOOM_MAX_DIM = 4000   # limite de px (lado maior) para não estourar memória em zoom alto

# Conectores que não contam como "palavra-chave" na hora de comparar nomes
_CONECTORES_NOME = {"DE", "DA", "DO", "DAS", "DOS", "E"}

# Palavras que costumam aparecer logo depois do nome em atestados/declarações
# — usadas para saber onde o nome "termina" no texto extraído
_ROTULOS_PARADA = (
    r"CPF|DATA|IDADE|SEXO|\bRG\b|NASCIMENTO|ATESTADO|DECLARA(?:C|Ç)AO|MEMED|"
    r"ENDERE(?:C|Ç)O|TELEFONE|E-?MAIL|TOKEN|ASSINADO|CRM|CID|CONV[EÊ]NIO|MATR[IÍ]CULA|"
    r"CARGO|SUPERIOR|[AÁ]REA|N[IÍ]VEL|FUN(?:C|Ç)[AÃ]O|SETOR|DEPARTAMENTO|"
    r"EMPRESA|UNIDADE|AVALIADOR|AVALIADO|COMPET[EÊ]NCIA"
)
_PADRAO_NOME = re.compile(
    r"(?:NOME|PACIENTE)\s*[:\-]?\s*"
    r"([A-ZÀ-Üa-zà-ü][A-ZÀ-Üa-zà-üçÇ'\.\s]{2,70}?)"
    r"(?=\s+(?:" + _ROTULOS_PARADA + r")\b|\n|$)",
    re.IGNORECASE,
)


def _extrair_nome_do_texto(texto: str) -> str:
    """O nome que aparece depois de um rótulo ('Paciente:', 'Nome:', 'Pessoa:', 'Name:'…) ou de uma frase
    ('Atesto que o Sr. …'). Havendo vários, fica o que mais parece um nome. '' se não achar."""
    if not texto:
        return ""
    cands = AN.candidatos_rotulados(texto, ROTULOS_NOME, FRASES_NOME)
    if not cands:
        return ""
    return max(cands, key=lambda n: (AN.pontuar_nome(n), -cands.index(n)))


def _tokens_nome(nome_normalizado: str) -> list:
    """Divide um nome normalizado em palavras úteis (ignora 'DE', 'DA'...)."""
    return [t for t in nome_normalizado.split()
            if t not in _CONECTORES_NOME and len(t) >= 2]


def _match_por_tokens(candidato_norm: str, nomes_norm_map: dict) -> str:
    """
    Compara um nome candidato (já normalizado) contra a base pelo conjunto
    de palavras, em vez de exigir o nome idêntico e contíguo. Exige que a
    primeira e a última palavra do nome da base estejam presentes no
    candidato (cobre casos de nome do meio diferente, abreviado, etc.).
    """
    nome, pct = _match_por_tokens_pct(candidato_norm, nomes_norm_map)
    return nome if pct >= 0.5 else ""


def _match_por_tokens_pct(candidato_norm: str, nomes_norm_map: dict):
    """Como _match_por_tokens, mas devolve (nome, percentual de palavras que bateram)."""
    cand_tokens = set(candidato_norm.split())
    if not cand_tokens:
        return "", 0.0
    melhor_nome, melhor_pct = "", 0.0
    for nome_norm, nome_original in nomes_norm_map.items():
        base_tokens = _tokens_nome(nome_norm)
        if not base_tokens:
            continue
        extremos_ok = base_tokens[0] in cand_tokens and base_tokens[-1] in cand_tokens
        if not extremos_ok:
            continue
        acertos = sum(1 for t in base_tokens if t in cand_tokens)
        pct = acertos / len(base_tokens)
        if pct > melhor_pct:
            melhor_pct = pct
            melhor_nome = nome_original
    return melhor_nome, melhor_pct


# ── Busca no texto INTEIRO do documento: o nome tem que aparecer JUNTO ─────────
# Antes, as palavras do nome podiam estar espalhadas pela página (ex.: CARLOS no
# cabeçalho da clínica, OLIVEIRA no nome do médico e JUNIOR no nome do paciente) e
# mesmo assim "confirmavam" uma pessoa que nem estava no documento. Agora todas as
# palavras do nome precisam cair numa mesma janela de palavras seguidas.
_JANELA_PALAVRAS = 12
_JANELA_PASSO = 2


def _janelas_do_texto(texto_norm: str, tam: int = _JANELA_PALAVRAS, passo: int = _JANELA_PASSO):
    palavras = texto_norm.split()
    if len(palavras) <= tam:
        if palavras:
            yield palavras
        return
    for i in range(0, len(palavras) - tam + passo, passo):
        yield palavras[i:i + tam]


def _match_por_janelas(texto_norm: str, nomes_norm_map: dict) -> str:
    """Versão de _match_por_tokens para o texto inteiro: só vale se o nome estiver agrupado."""
    melhor_nome, melhor_pct = "", 0.0
    for janela in _janelas_do_texto(texto_norm):
        nome, pct = _match_por_tokens_pct(" ".join(janela), nomes_norm_map)
        if nome and pct >= 0.75 and pct > melhor_pct:      # sem rótulo "Nome:", exige mais (3 de 4 palavras, nomes de 3 palavras: todas)
            melhor_nome, melhor_pct = nome, pct
            if pct >= 1.0:
                break
    return melhor_nome


# ── Semelhança entre nomes (tolera letras trocadas pelo OCR) ──────────────────
# Letras que o OCR costuma confundir entre si (ex.: SOUZA lido como BOUZA).
_GRUPOS_OCR = ("SZB58", "O0Q", "I1L", "UV")      # Z junto do S: SOUZA/SOUSA (grafia) também conta como "parecido"
_CANON_OCR = {c: g[0] for g in _GRUPOS_OCR for c in g}


def _canon_ocr(palavra: str) -> str:
    return "".join(_CANON_OCR.get(c, c) for c in palavra)


@lru_cache(maxsize=300000)
def _sim_palavra(a: str, b: str) -> float:
    """Semelhança (0–1) entre duas palavras já normalizadas. Palavras com menos
    de 4 letras só valem se forem iguais (ou iguais após as confusões do OCR)."""
    if a == b:
        return 1.0
    if abs(len(a) - len(b)) > 2:
        return 0.0
    ca, cb = _canon_ocr(a), _canon_ocr(b)
    if min(len(a), len(b)) < 4:
        return 0.97 if ca == cb else 0.0
    melhor = 0.0
    for x, y, fator in ((a, b, 1.0), (ca, cb, 0.97)):
        sm = SequenceMatcher(None, x, y)
        if sm.real_quick_ratio() < 0.6 or sm.quick_ratio() < 0.6:
            continue
        melhor = max(melhor, sm.ratio() * fator)
    return melhor


def _ranquear_nomes(cand_tokens, nomes_norm_map: dict, limiar_palavra: float = 0.8,
                    min_pct: float = 0.5) -> list:
    """
    Compara as palavras do candidato com cada nome da base, aceitando palavras
    PARECIDAS (não só idênticas). Continua exigindo que a primeira e a última
    palavra do nome da base tenham correspondente no candidato.
    Devolve [(pct_palavras, semelhança_média, nome_original), ...], melhores primeiro.
    """
    cand = sorted({t for t in cand_tokens if len(t) >= 2})
    if not cand:
        return []
    cand_set = set(cand)
    por_tam = {}
    for c in cand:
        por_tam.setdefault(len(c), []).append(c)
    memo = {}

    def melhor_para(token: str) -> float:
        if token in cand_set:
            return 1.0
        if token in memo:
            return memo[token]
        melhor = 0.0
        for tam in range(len(token) - 2, len(token) + 3):
            for c in por_tam.get(tam, ()):
                s = _sim_palavra(token, c)
                if s > melhor:
                    melhor = s
        memo[token] = melhor if melhor >= limiar_palavra else 0.0
        return memo[token]

    # Etapas baratas primeiro: sobrenome → primeiro nome → palavras do meio.
    # Só quem passa por uma etapa chega à seguinte.
    tokens_por_nome = {}
    for nome_norm, nome_original in nomes_norm_map.items():
        bt = _tokens_nome(nome_norm)
        if bt:
            tokens_por_nome[nome_original] = bt

    resultados = []
    for nome_original, bt in tokens_por_nome.items():
        s_ult = melhor_para(bt[-1])
        if s_ult == 0.0:
            continue
        s_pri = melhor_para(bt[0]) if len(bt) > 1 else s_ult
        if s_pri == 0.0:
            continue
        meio = [melhor_para(t) for t in bt[1:-1]]
        sims = ([s_pri] + meio + [s_ult]) if len(bt) > 1 else [s_ult]
        pct = sum(1 for x in sims if x > 0) / len(bt)
        if pct < min_pct:
            continue
        resultados.append((pct, sum(sims) / len(bt), nome_original))
    resultados.sort(key=lambda r: (r[0], r[1]), reverse=True)
    return resultados


def _match_aproximado(candidato_norm: str, nomes_norm_map: dict,
                      limiar_palavra: float = 0.8, min_pct: float = 0.5):
    """Devolve (nome, alternativas). `nome` fica vazio se nada serviu ou se há
    dois nomes igualmente prováveis (ambiguidade — melhor o usuário escolher)."""
    ranking = _ranquear_nomes(candidato_norm.split(), nomes_norm_map, limiar_palavra, min_pct)
    if not ranking:
        return "", []
    alternativas = [r[2] for r in ranking[:5]]
    topo = ranking[0]
    if len(ranking) > 1:
        seg = ranking[1]
        if seg[2] != topo[2] and abs(seg[0] - topo[0]) < 0.01 and abs(seg[1] - topo[1]) < 0.03:
            return "", alternativas
    return topo[2], alternativas


def _match_aproximado_janelas(texto_norm: str, nomes_norm_map: dict,
                              limiar_palavra: float = 0.8, min_pct: float = 0.5):
    """_match_aproximado para o texto inteiro, olhando uma janela de palavras seguidas por vez
    (devolve o melhor resultado entre as janelas: (nome, alternativas))."""
    melhor = ("", [], 0.0, 0.0)               # nome, alternativas, pct, similaridade
    for janela in _janelas_do_texto(texto_norm):
        ranking = _ranquear_nomes(janela, nomes_norm_map, limiar_palavra, min_pct)
        if not ranking:
            continue
        topo = ranking[0]
        if (topo[0], topo[1]) > (melhor[2], melhor[3]):
            ambiguo = (len(ranking) > 1 and ranking[1][2] != topo[2]
                       and abs(ranking[1][0] - topo[0]) < 0.01 and abs(ranking[1][1] - topo[1]) < 0.03)
            melhor = ("" if ambiguo else topo[2], [r[2] for r in ranking[:5]], topo[0], topo[1])
    return melhor[0], melhor[1]


# ── Presets de precisão do OCR ────────────────────────────────────────────────
# dpi         → resolução usada ao converter páginas de PDF em imagem
# psm         → "Page Segmentation Mode" do Tesseract (como ele varre o layout)
# preprocess  → nível de tratamento de imagem antes do OCR
# upscale_min → tamanho mínimo (lado maior, em px) antes de ampliar a imagem
QUALIDADE_PRESETS = {
    "rapido": {
        "label": "⚡ Rápido",
        "desc":  "Mais veloz. Pode errar em fotos tortas, escuras ou de baixa qualidade.",
        "dpi": 100, "psm": "3", "preprocess": None, "upscale_min": 0,
    },
    "padrao": {
        "label": "⚖ Padrão",
        "desc":  "Equilíbrio entre velocidade e precisão (recomendado).",
        "dpi": 200, "psm": "3", "preprocess": "leve", "upscale_min": 1200,
    },
    "alta": {
        "label": "🔬 Alta precisão",
        "desc":  "Mais lento. Ideal para fotos de celular, tortas, borradas ou escuras.",
        "dpi": 350, "psm": "6", "preprocess": "forte", "upscale_min": 2000,
    },
}
QUALIDADE_PADRAO = "padrao"

# ── Visual (o mesmo do Central PDF e do Editor PDF: escolha em "Visual") ─────────────────────────────────────────────
import tema_central as _tema
from tema_central import esc
_P = _tema.PALETA
BG       = _P["fundo"]          # fundo da janela
PANEL    = _P["cartao"]         # cartões / cabeçalho
CARD     = _P["botao"]          # botão neutro
ENTRY    = _P["campo"]
ACC      = _P["acento"]
ACC_TXT  = _P["acento_txt"]
GRN      = _P["ok"]
RED      = _P["erro"]
YEL      = _P["aviso"]
FG       = _P["texto"]
FG2      = _P["suave"]
BORDA    = _P["borda"]
DARK_GRN = ACC                  # botão principal
PERIGO_BG = _P["perigo_bg"]
VISOR    = _P["visor"]          # fundo atrás do documento
VISOR_TXT = "#e8e8ee"
FONTE    = _tema.FONTE


def _estilo_botao(bg, font):
    if bg == DARK_GRN:
        return "Accent.TButton"
    if bg == PERIGO_BG:
        return "Perigo.TButton"
    if bg == BG:
        return "Discreto.TButton"
    if bg == PANEL:
        return "DiscretoCartao.TButton"
    tam = font[1] if isinstance(font, tuple) and len(font) > 1 and isinstance(font[1], int) else 10
    return "Barra.TButton" if tam <= 9 else "TButton"


def Botao(parent, text="", command=None, bg=None, font=None, width=None, state=None, **_ignorado):
    """Botão no visual do tema (aceita os argumentos do tk.Button antigo e escolhe o estilo pela cor pedida)."""
    kw = {"text": text, "style": _estilo_botao(bg, font), "cursor": "hand2"}
    if command is not None:
        kw["command"] = command
    if width is not None:
        kw["width"] = width
    b = ttk.Button(parent, **kw)
    if state:
        b.config(state=state)
    return b


def Campo(parent, textvariable=None, font=None, width=None, state=None, **_ignorado):
    kw = {}
    if textvariable is not None:
        kw["textvariable"] = textvariable
    if font is not None:
        kw["font"] = font
    if width is not None:
        kw["width"] = width
    e = ttk.Entry(parent, **kw)
    if state:
        e.config(state=state)
    return e


def Marca(parent, text="", variable=None, command=None, bg=None, **_ignorado):
    kw = {"text": text, "cursor": "hand2"}
    if bg == PANEL:
        kw["style"] = "Cartao.TCheckbutton"
    if variable is not None:
        kw["variable"] = variable
    if command is not None:
        kw["command"] = command
    return ttk.Checkbutton(parent, **kw)


def Opcao(parent, text="", variable=None, value=None, command=None, bg=None, takefocus=None, **_ignorado):
    kw = {"text": text, "cursor": "hand2"}
    if bg == PANEL:
        kw["style"] = "Cartao.TRadiobutton"
    if variable is not None:
        kw["variable"] = variable
    if value is not None:
        kw["value"] = value
    if command is not None:
        kw["command"] = command
    if takefocus is not None:
        kw["takefocus"] = takefocus
    return ttk.Radiobutton(parent, **kw)


def _estilos_extras():
    """Estilos que só este programa usa (botão discreto, marcas sobre cartão)."""
    st = ttk.Style()
    P = _P
    for nome, fundo in (("Discreto.TButton", P["fundo"]), ("DiscretoCartao.TButton", P["cartao"])):
        st.configure(nome, background=fundo, foreground=P["suave"], bordercolor=fundo, lightcolor=fundo, darkcolor=fundo,
                     borderwidth=0, padding=(esc(8), esc(4)))
        st.map(nome, background=[("active", P["botao_hover"]), ("pressed", P["botao_press"])],
               foreground=[("active", P["texto"])], bordercolor=[("active", P["botao_hover"])],
               lightcolor=[("active", P["botao_hover"])], darkcolor=[("active", P["botao_hover"])])
    for nome in ("Cartao.TCheckbutton", "Cartao.TRadiobutton"):
        st.configure(nome, background=P["cartao"], foreground=P["texto"])
        st.map(nome, background=[("active", P["cartao"])])


def _preprocessar_imagem(img, nivel: str):
    """Aplica tratamento de imagem para melhorar a leitura do OCR."""
    if not nivel:
        return img
    try:
        img = img.convert("L")               # tons de cinza
        img = ImageOps.autocontrast(img)      # realça contraste
        if nivel == "forte":
            img = img.filter(ImageFilter.SHARPEN)
            img = img.filter(ImageFilter.MedianFilter(size=3))  # reduz ruído
        return img
    except Exception:
        return img


def _redimensionar_se_pequena(img, minimo: int):
    """Amplia a imagem se ela for menor que o mínimo recomendado para OCR."""
    if not minimo:
        return img
    try:
        w, h = img.size
        maior_lado = max(w, h)
        if maior_lado < minimo:
            escala = minimo / maior_lado
            img = img.resize((int(w * escala), int(h * escala)), Image.LANCZOS)
        return img
    except Exception:
        return img


def _aplicar_crop_fracionario(img, crop):
    """
    Recorta a imagem usando frações (esquerda, topo, direita, baixo) entre
    0 e 1 — assim funciona independente da resolução real da imagem (a
    pré-visualização e a imagem usada no OCR podem ter DPIs diferentes).
    """
    if not crop:
        return img
    try:
        iw, ih = img.size
        l, t, r, b = crop
        box = (
            max(0, min(int(l * iw), iw)),
            max(0, min(int(t * ih), ih)),
            max(0, min(int(r * iw), iw)),
            max(0, min(int(b * ih), ih)),
        )
        if box[2] - box[0] < 5 or box[3] - box[1] < 5:
            return img  # recorte inválido/ínfimo — usa a imagem inteira
        return img.crop(box)
    except Exception:
        return img


def _ocr_com_fallback(img, psm_inicial: str) -> str:
    """
    Roda o Tesseract com o modo de leitura (PSM) escolhido. Se não achar
    NADA de texto (comum em formulários/tabelas com muitas linhas de grade,
    que confundem a detecção automática de layout), tenta automaticamente
    outros modos antes de desistir:
      6  → "bloco uniforme de texto" (bom para texto corrido simples)
      11 → "texto esparso" (bom para tabelas/formulários com texto espalhado
           em células, o caso mais comum de falha)
      4  → "coluna única de tamanhos variados"
    """
    tentativas = [psm_inicial]
    for alt in ("6", "11", "4"):
        if alt not in tentativas:
            tentativas.append(alt)

    for psm in tentativas:
        try:
            texto = pytesseract.image_to_string(
                img, lang=_TESS_LANG, config=f"--psm {psm}")
            if texto and texto.strip():
                return texto
        except Exception:
            continue
    return ""


# ═════════════════════════════════════════════════════════════════════════════
class App:
# ═════════════════════════════════════════════════════════════════════════════

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(f"Renomear Docs   ·   v{VERSAO}")
        self._sessao = cpdf_app.Sessao(NOME_PROGRAMA, VERSAO) if cpdf_app else None   # log do lote em arquivo
        _aplicar_icone(self.root)
        self.root.configure(bg=BG)

        # Estado de processamento
        self.files:       list = []
        self.idx:         int  = 0
        self.todos_nomes: list = []
        self._nomes_norm_map: dict = {}
        self._re_por_nome: dict = {}
        self._photo             = None
        self.renomeados:  int  = 0
        self.pulados:     int  = 0
        self._ocr_token         = None
        self._cache_render: dict = {}   # {caminho: imagem PIL 150 dpi} — próximo arquivo, pré-carregado
        self._cache_ocr:    dict = {}   # {(caminho, qualidade): (texto, diag)} — OCR pré-feito
        self._nome_editado      = False
        self._rotacao:    int   = 0     # graus (0/90/180/270) aplicados ao arquivo atual
        self._zoom:       float = 1.0   # multiplicador de zoom sobre "ajustar à tela"
        self._img_atual          = None # imagem PIL (já rotacionada) do arquivo atual
        self._render_info        = (0, 0, 1.0)  # (x, y, escala) do último desenho no canvas
        self._drag_inicio        = None
        self._arrastou           = False
        self._fila_envio: list   = []   # arquivos já conferidos, aguardando o ENVIO (só acontece depois do último arquivo)
        self._pagina:     int    = 0    # página do PDF que está na tela (0 = 1ª)
        self._n_paginas:  int    = 1
        self._sem_rede           = False
        self._tipo_manual        = False   # a pessoa escolheu o tipo à mão neste documento (a regra não troca mais)
        self._aplicando_tipo     = False
        self._texto_ocr_atual    = ""

        # Variáveis Tk
        self.var_pasta        = tk.StringVar()
        self.var_ativos       = tk.StringVar()
        self.var_deslig       = tk.StringVar()
        self.var_nome         = tk.StringVar()
        self.var_re           = tk.StringVar()
        self.var_usar_re      = tk.BooleanVar(value=True)   # NOVO — usar RE no nome final?
        self.var_usar_data    = tk.BooleanVar(value=False)  # incluir data do atestado no nome?
        self.var_data         = tk.StringVar()
        self.var_tipo         = tk.StringVar(value=DOC_TYPES[0] if DOC_TYPES else "")
        self.var_novo_tipo    = tk.StringVar()
        self.var_ocr_qualidade      = tk.StringVar(value=QUALIDADE_PADRAO)
        self.var_pasta_rede         = tk.StringVar()
        self.var_copiar_rede_ativo  = tk.BooleanVar(value=True)
        self.var_subpasta_processados = tk.StringVar(value="PROCESSADOS")
        self.var_nomes_comuns       = tk.BooleanVar(value=True)    # reconhecer nomes comuns no texto (sem planilha)

        # Carregar JSON salvo
        primeira_vez = not CONFIG_PATH.exists()                 # 1ª instalação: ainda não existe o config.json
        self._cfg = self._load_json()
        self.var_pasta.set( self._cfg.get("pasta", ""))
        self.var_ativos.set(self._cfg.get("excel_ativos", ""))
        self.var_deslig.set(self._cfg.get("excel_desligados", ""))
        if caminhos:
            caminhos.vincular(self.var_ativos, "planilha_funcionarios")   # a planilha de ativos é a mesma dos outros programas
        self.var_ocr_qualidade.set(self._cfg.get("ocr_qualidade", QUALIDADE_PADRAO))
        self.var_pasta_rede.set(self._cfg.get("pasta_rede", ""))
        self.var_copiar_rede_ativo.set(self._cfg.get("copiar_rede_ativo", True))
        self.var_subpasta_processados.set(self._cfg.get("subpasta_processados", "PROCESSADOS"))
        self.var_usar_re.set(self._cfg.get("usar_re", True))   # NOVO
        self.var_usar_data.set(self._cfg.get("usar_data", False))
        self.var_nomes_comuns.set(self._cfg.get("usar_nomes_comuns", True))
        if self._cfg.get("doc_types"):
            DOC_TYPES.clear()
            DOC_TYPES.extend(self._cfg["doc_types"])
        if isinstance(self._cfg.get("doc_regras"), dict):
            DOC_REGRAS.clear()
            DOC_REGRAS.update({k: str(v) for k, v in self._cfg["doc_regras"].items()})
        if self._cfg.get("rotulos_nome"):
            ROTULOS_NOME[:] = [str(x) for x in self._cfg["rotulos_nome"] if str(x).strip()]

        # Tesseract: tenta caminho salvo, senão detecta automaticamente
        caminho_salvo = (caminhos.get("tesseract") if caminhos else "") or self._cfg.get("tesseract_path", "")
        if caminho_salvo and os.path.isfile(caminho_salvo):
            _testar_tesseract(caminho_salvo)
        else:
            auto = _detectar_tesseract()
            if auto:
                _testar_tesseract(auto)

        # Poppler: idem — tenta caminho salvo, senão detecta automaticamente
        poppler_salvo = (caminhos.get("poppler") if caminhos else "") or self._cfg.get("poppler_path", "")
        if poppler_salvo and os.path.isdir(poppler_salvo):
            _testar_poppler(poppler_salvo)
        else:
            _testar_poppler(_detectar_poppler())
        if caminhos:                       # o que foi achado/validado vale para os outros programas também
            if TESSERACT_OK and TESSERACT_CAMINHO:
                caminhos.set("tesseract", TESSERACT_CAMINHO)
            if POPPLER_CAMINHO:
                caminhos.set("poppler", POPPLER_CAMINHO)

        self._tela_config()
        if _tema.tutorial_automatico("renomear_docs", primeira_vez):
            self.root.after(1200, self._abrir_tutorial)
        if cpdf_app:
            ajuda = cpdf_app.instalar_menu(self.root, NOME_PROGRAMA, VERSAO, os.getcwd())
            if ajuda is not None:
                ajuda.add_separator()
                ajuda.add_command(label="🎨 Visual do programa…", command=self._abrir_visual)
                ajuda.add_command(label="❓ Tutorial (5 passos)…", command=self._abrir_tutorial)
        if drop_nativo is not None and drop_nativo.disponivel():
            self._drop = drop_nativo.habilitar(self.root, self._soltou_caminhos)       # arrastar arquivos para a janela

    # ══════════════════════════════════════════════════════════════════════════
    # JSON
    # ══════════════════════════════════════════════════════════════════════════

    def _load_json(self) -> dict:
        # Primeira abertura: se o pacote traz um padrão (pasta 'padrao'), usa-o como configuração inicial.
        if not CONFIG_PATH.exists():
            padrao = Path(__file__).parent / "padrao" / CONFIG_PATH.name
            if padrao.is_file():
                try:
                    shutil.copy2(padrao, CONFIG_PATH)
                except Exception:
                    pass
        if CONFIG_PATH.exists():
            try:
                return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            except Exception:
                pass
        return {}

    def _pasta_para_salvar(self) -> str:
        """Se foi escolhido um arquivo avulso, grava a pasta que estava antes."""
        p = self.var_pasta.get().strip()
        if p and os.path.isfile(p):
            return getattr(self, "_pasta_anterior", "")
        return p

    def _save_json(self) -> bool:
        cfg = {
            "pasta":               self._pasta_para_salvar(),
            "excel_ativos":        self.var_ativos.get().strip(),
            "excel_desligados":    self.var_deslig.get().strip(),
            "doc_types":           list(DOC_TYPES),
            "tesseract_path":      TESSERACT_CAMINHO,
            "poppler_path":        POPPLER_CAMINHO,
            "ocr_qualidade":       self.var_ocr_qualidade.get(),
            "pasta_rede":          self.var_pasta_rede.get().strip(),
            "copiar_rede_ativo":   bool(self.var_copiar_rede_ativo.get()),
            "subpasta_processados": self.var_subpasta_processados.get().strip(),
            "usar_re":             bool(self.var_usar_re.get()),   # NOVO
            "usar_data":           bool(self.var_usar_data.get()),
            "usar_nomes_comuns":   bool(self.var_nomes_comuns.get()),
            "doc_regras":          {k: v for k, v in DOC_REGRAS.items() if k in DOC_TYPES and v.strip()},
            "rotulos_nome":        list(ROTULOS_NOME),
        }
        try:
            CONFIG_PATH.write_text(
                json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
            return True
        except Exception as e:
            messagebox.showerror("Erro ao salvar config", str(e))
            return False

    # ══════════════════════════════════════════════════════════════════════════
    # TELA 1 — Configuração
    # ══════════════════════════════════════════════════════════════════════════

    def _tela_config(self):
        for w in self.root.winfo_children():
            w.destroy()
        try:
            self.root.unbind_all("<MouseWheel>")
        except Exception:
            pass
        self.root.geometry(_tema.tam_janela(self.root, 920, 740))
        self.root.minsize(*_tema.caber(self.root, 760, 560))
        self.root.resizable(True, True)

        # ── cabeçalho ──
        hdr = tk.Frame(self.root, bg=PANEL)
        hdr.pack(fill="x")
        tk.Label(hdr, text="📋", font=("Segoe UI Emoji", 22), bg=PANEL, fg=ACC).pack(side="left", padx=(20, 8), pady=10)
        tit = tk.Frame(hdr, bg=PANEL)
        tit.pack(side="left", pady=10)
        tk.Label(tit, text="Renomear Docs", font=("Segoe UI", 15, "bold"), bg=PANEL, fg=FG).pack(anchor="w")
        tk.Label(tit, text="Escolha a pasta, confira cada documento e renomeie — o OCR sugere o nome da pessoa.",
                 font=("Segoe UI", 9), bg=PANEL, fg=FG2).pack(anchor="w")
        Botao(hdr, text="🎨  Visual", command=self._abrir_visual, bg=PANEL).pack(side="right", padx=(0, 20))
        Botao(hdr, text="❓  Tutorial", command=self._abrir_tutorial, bg=PANEL).pack(side="right", padx=(0, 4))
        tk.Frame(self.root, bg=BORDA, height=1).pack(fill="x")

        # ── rodapé fixo: o botão principal fica sempre à vista ──
        rod = tk.Frame(self.root, bg=PANEL)
        rod.pack(side="bottom", fill="x")
        tk.Frame(rod, bg=BORDA, height=1).pack(fill="x")
        rin = tk.Frame(rod, bg=PANEL)
        rin.pack(fill="x", padx=20, pady=10)
        Botao(rin, text="▶  Começar a renomear", command=self._rodar, bg=DARK_GRN).pack(side="right")
        Botao(rin, text="💾  Salvar", command=self._salvar_cfg).pack(side="right", padx=(0, 8))
        self._sv_aviso = tk.StringVar(value="")
        tk.Label(rin, textvariable=self._sv_aviso, font=("Segoe UI", 9), bg=PANEL, fg=YEL, wraplength=esc(520),
                 justify="left", anchor="w").pack(side="left", fill="x", expand=True)

        # ── corpo com rolagem ──
        corpo = tk.Frame(self.root, bg=BG)
        corpo.pack(fill="both", expand=True)
        canvas = tk.Canvas(corpo, bg=BG, highlightthickness=0)
        sb = ttk.Scrollbar(corpo, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        body = tk.Frame(canvas, bg=BG)
        jan = canvas.create_window((0, 0), window=body, anchor="nw")

        def _ajustar(_e=None):
            larg = max(canvas.winfo_width(), 1)
            w = min(max(larg - esc(40), esc(300)), esc(860))
            canvas.itemconfigure(jan, width=w)
            canvas.coords(jan, max(0, (larg - w) // 2), 0)               # conteúdo centralizado, com largura máxima
            canvas.configure(scrollregion=(0, 0, larg, max(body.winfo_reqheight(), 1)))
        canvas.bind("<Configure>", _ajustar)
        body.bind("<Configure>", _ajustar)

        def _roda(event):
            try:
                if body.winfo_height() > canvas.winfo_height():
                    canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass
        canvas.bind_all("<MouseWheel>", _roda)

        self._sv_pasta_ok = tk.StringVar(value="")
        self._sv_ativos_ok = tk.StringVar(value="")
        self._sv_deslig_ok = tk.StringVar(value="")
        self._sv_rede_ok = tk.StringVar(value="")
        self._sv_tipos = tk.StringVar(value="")
        self._chips = []

        def cartao(numero, titulo, dica=None):
            ext = tk.Frame(body, bg=PANEL, highlightthickness=1, highlightbackground=BORDA)
            ext.pack(fill="x", pady=(14, 0))
            cab = tk.Frame(ext, bg=PANEL)
            cab.pack(fill="x", padx=16, pady=(12, 0))
            tk.Label(cab, text=f" {numero} ", font=("Segoe UI", 9, "bold"), bg=ACC, fg=ACC_TXT).pack(side="left")
            tk.Label(cab, text="  " + titulo, font=("Segoe UI", 11, "bold"), bg=PANEL, fg=FG).pack(side="left")
            if dica:
                tk.Label(ext, text=dica, font=("Segoe UI", 9), bg=PANEL, fg=FG2, wraplength=esc(780), justify="left"
                         ).pack(anchor="w", padx=16, pady=(3, 0))
            inner = tk.Frame(ext, bg=PANEL)
            inner.pack(fill="x", padx=16, pady=(8, 14))
            inner.columnconfigure(0, weight=1)
            return inner

        def chip(parent, var, row, colspan=4):
            lb = tk.Label(parent, textvariable=var, font=("Segoe UI", 9), bg=PANEL, fg=FG2, anchor="w", justify="left",
                          wraplength=esc(760))
            lb.grid(row=row, column=0, columnspan=colspan, sticky="w", pady=(3, 0))
            self._chips.append((var, lb))

        def linha_arquivo(inner, r, rotulo, var, status_var, pasta):
            tk.Label(inner, text=rotulo, font=("Segoe UI", 9, "bold"), bg=PANEL, fg=FG2
                     ).grid(row=r, column=0, columnspan=4, sticky="w", pady=(12 if r else 0, 3))
            Campo(inner, textvariable=var, state="readonly").grid(row=r + 1, column=0, sticky="ew", padx=(0, 6))

            def escolher():
                p = (filedialog.askdirectory(title=rotulo) if pasta else
                     filedialog.askopenfilename(title=rotulo, filetypes=[("Excel / CSV", "*.xlsx *.xls *.xlsm *.csv")]))
                if p:
                    var.set(p)
                    self._atualizar_badges()
            Botao(inner, text="📂  Escolher…", command=escolher).grid(row=r + 1, column=1)
            if pasta:
                def um_arquivo():
                    p = filedialog.askopenfilename(title="Escolher UM arquivo (só nesta execução)",
                                                   filetypes=[("PDF e imagens", "*.pdf *.jpg *.jpeg *.png"), ("Todos", "*.*")])
                    if p:
                        atual = var.get().strip()
                        if atual and os.path.isdir(atual):
                            self._pasta_anterior = atual   # volta a esta pasta ao salvar
                        var.set(p)
                        self._atualizar_badges()
                Botao(inner, text="📄  Um arquivo", command=um_arquivo).grid(row=r + 1, column=2, padx=(4, 0))
            Botao(inner, text="✖", width=3, command=lambda: [var.set(""), self._atualizar_badges()]
                  ).grid(row=r + 1, column=3, padx=(4, 0))
            chip(inner, status_var, r + 2)

        # 1) o que renomear
        c1 = cartao("1", "O que renomear", "A pasta é opcional: você também pode arrastar PDFs/fotos para a janela. A planilha de nomes (só uma coluna de nomes já serve) também é opcional.")
        linha_arquivo(c1, 0, "Pasta com os documentos", self.var_pasta, self._sv_pasta_ok, True)
        linha_arquivo(c1, 3, "Base de nomes (planilha com a coluna NOME) — opcional", self.var_ativos, self._sv_ativos_ok, False)
        linha_arquivo(c1, 6, "2ª base de nomes — opcional", self.var_deslig, self._sv_deslig_ok, False)
        tk.Label(c1, text="Formato da planilha: coluna NOME (obrigatória) e, se quiser, NÚMERO DE REGISTRO (RE, matrícula, código…). "
                          "O campo de registro só aparece na conferência se a planilha tiver essa coluna.",
                 font=("Segoe UI", 8), bg=PANEL, fg=FG2, wraplength=esc(560), justify="left"
                 ).grid(row=10, column=0, columnspan=3, sticky="w", pady=(10, 0))
        Botao(c1, text="📄  Criar planilha modelo…", command=self._criar_planilha_modelo).grid(row=10, column=3, sticky="e", pady=(10, 0))
        Marca(c1, text="Reconhecer nomes comuns no texto (Paciente:, Nome:, Pessoa:… e uma lista de nomes e sobrenomes) — funciona mesmo sem planilha",
              variable=self.var_nomes_comuns, bg=PANEL, command=self._save_json).grid(row=9, column=0, columnspan=4, sticky="w", pady=(12, 0))

        # 2) como ler (OCR)
        c2 = cartao("2", "Como ler o documento (OCR)")
        for k, (chave, preset) in enumerate(QUALIDADE_PRESETS.items()):
            Opcao(c2, text=preset["label"], variable=self.var_ocr_qualidade, value=chave, bg=PANEL,
                  command=self._salvar_cfg).grid(row=k, column=0, sticky="w", pady=2)
            tk.Label(c2, text=preset["desc"], font=("Segoe UI", 9), bg=PANEL, fg=FG2, wraplength=esc(520), justify="left"
                     ).grid(row=k, column=1, columnspan=3, sticky="w", padx=(10, 0))
        tk.Frame(c2, bg=BORDA, height=1).grid(row=3, column=0, columnspan=4, sticky="ew", pady=(10, 8))
        tk.Label(c2, text="Tesseract — o programa que lê o texto das imagens", font=("Segoe UI", 9, "bold"), bg=PANEL, fg=FG2
                 ).grid(row=4, column=0, sticky="w")
        Botao(c2, text="🔧  Configurar…", command=self._configurar_tesseract).grid(row=4, column=1, columnspan=3, sticky="e")
        self._sv_ocr_status = tk.StringVar()
        chip(c2, self._sv_ocr_status, 5)
        tk.Label(c2, text="Poppler — transforma PDF escaneado em imagem para o OCR", font=("Segoe UI", 9, "bold"), bg=PANEL, fg=FG2
                 ).grid(row=6, column=0, sticky="w", pady=(10, 0))
        Botao(c2, text="🔧  Configurar…", command=self._configurar_poppler).grid(row=6, column=1, columnspan=3, sticky="e", pady=(10, 0))
        self._sv_poppler_status = tk.StringVar()
        chip(c2, self._sv_poppler_status, 7)

        # 3) depois de renomear
        c3 = cartao("3", "Depois de renomear")
        tk.Label(c3, text="Mover o original para a subpasta:", font=("Segoe UI", 9, "bold"), bg=PANEL, fg=FG2
                 ).grid(row=0, column=0, sticky="w")
        Campo(c3, textvariable=self.var_subpasta_processados, width=18).grid(row=0, column=1, sticky="w", padx=(8, 0))
        tk.Label(c3, text="vazio = não mover (cuidado: o arquivo pode ser lido de novo depois)", font=("Segoe UI", 8),
                 bg=PANEL, fg=FG2).grid(row=0, column=2, columnspan=2, sticky="w", padx=(8, 0))
        tk.Frame(c3, bg=BORDA, height=1).grid(row=1, column=0, columnspan=4, sticky="ew", pady=(10, 8))
        Marca(c3, text="Copiar também para uma pasta de rede", variable=self.var_copiar_rede_ativo, bg=PANEL,
              command=lambda: [self._save_json(), self._atualizar_badges()]).grid(row=2, column=0, columnspan=4, sticky="w")
        Campo(c3, textvariable=self.var_pasta_rede, state="readonly").grid(row=3, column=0, sticky="ew", padx=(0, 6), pady=(6, 0))

        def _pick_rede():
            p = filedialog.askdirectory(title="Pasta de rede (destino)")
            if p:
                self.var_pasta_rede.set(p)
                self._atualizar_badges()
        Botao(c3, text="📂  Escolher…", command=_pick_rede).grid(row=3, column=1, pady=(6, 0))
        Botao(c3, text="✖", width=3, command=lambda: [self.var_pasta_rede.set(""), self._atualizar_badges()]
              ).grid(row=3, column=3, padx=(4, 0), pady=(6, 0))
        chip(c3, self._sv_rede_ok, 4)
        tk.Label(c3, text="O arquivo é copiado (o original local é mantido). Se já existir «NOME - TIPO» em qualquer subpasta, "
                          "o novo recebe numeral romano: II, III, IV…", font=("Segoe UI", 8), bg=PANEL, fg=FG2,
                 wraplength=esc(760), justify="left").grid(row=5, column=0, columnspan=4, sticky="w", pady=(4, 0))

        # 4) tipos de documento
        c4 = cartao("4", "Tipos de documento (sufixos) e regras", "✨ = tem regra: o programa escolhe o tipo sozinho pelo texto do documento (você ainda pode trocar à mão).")
        tk.Label(c4, textvariable=self._sv_tipos, font=("Segoe UI", 9), bg=PANEL, fg=FG, wraplength=esc(600), justify="left"
                 ).grid(row=0, column=0, sticky="w")
        Botao(c4, text="⚙  Editar tipos…", command=self._personalizar_tipos).grid(row=0, column=1, sticky="e")
        self._atualizar_tipos_txt()
        tk.Frame(body, bg=BG, height=esc(16)).pack()

        self._atualizar_ocr_status()
        self._atualizar_poppler_status()
        self._atualizar_badges()

    def _criar_planilha_modelo(self):
        """Grava uma planilha de exemplo (NOME e NÚMERO DE REGISTRO) para a pessoa preencher."""
        destino = filedialog.asksaveasfilename(title="Salvar a planilha modelo", defaultextension=".xlsx",
                                               initialfile="modelo_base_de_nomes.xlsx", filetypes=[("Excel", "*.xlsx")])
        if not destino:
            return
        try:
            import openpyxl
            from openpyxl.styles import Font
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Nomes"
            ws.append(["NOME", "NÚMERO DE REGISTRO"])
            for linha in (("MARIA APARECIDA SOUZA", "1001"), ("JOSÉ CARLOS LIMA", "1002"), ("ANA PAULA RIBEIRO", "1003")):
                ws.append(list(linha))
            for c in ws[1]:
                c.font = Font(bold=True)
            ws.column_dimensions["A"].width = 42
            ws.column_dimensions["B"].width = 24
            ajuda = wb.create_sheet("Como preencher")
            for l in ("Coluna NOME: o nome completo da pessoa (obrigatória). Pode ser só essa coluna.",
                      "Coluna NÚMERO DE REGISTRO: opcional (RE, matrícula, código…). Se existir, o programa mostra o campo de registro e",
                      "pode colocar o número no nome do arquivo (NOME - REGISTRO - TIPO).",
                      "Apague as linhas de exemplo e cole a sua lista. Pode ter mais colunas: elas são ignoradas."):
                ajuda.append([l])
            ajuda.column_dimensions["A"].width = 120
            wb.save(destino)
        except Exception as e:
            messagebox.showerror("Planilha modelo", f"Não consegui criar a planilha:\n{e}", parent=self.root)
            return
        if messagebox.askyesno("Planilha modelo", f"Planilha criada:\n{destino}\n\nAbrir agora para preencher?", parent=self.root):
            try:
                os.startfile(destino)
            except Exception:
                pass

    def _atualizar_tipos_txt(self):
        v = getattr(self, "_sv_tipos", None)
        if v is not None:
            v.set("   ·   ".join((t_ + " ✨") if DOC_REGRAS.get(t_, "").strip() else t_ for t_ in DOC_TYPES) if DOC_TYPES else "(nenhum)")

    def _pintar_chips(self):
        """Cor do status: verde quando está tudo certo, amarelo quando precisa de atenção, cinza quando é só informação."""
        for var, lb in getattr(self, "_chips", []):
            try:
                txt = var.get()
                lb.config(fg=GRN if "✅" in txt else (YEL if ("⚠" in txt or "❌" in txt) else FG2))
            except Exception:
                pass

    def _abrir_tutorial(self):
        """Tutorial de 5 passos (pulável)."""
        passos = [
            ("Comece pela pasta — ou sem ela", "Escolha a pasta com os PDFs/fotos e clique em “Começar a renomear”. "
             "Se preferir, comece sem pasta: a tela de conferência abre vazia e você ARRASTA os arquivos (ou pastas) para a janela.", None),
            ("Planilha de nomes (opcional)", "Com uma planilha (coluna NOME; e, se quiser, NÚMERO DE REGISTRO) o programa confirma e corrige o nome lido. "
             "Sem planilha ele usa uma lista de nomes comuns e as palavras “Paciente:”, “Nome:”, “Pessoa:”…\n\n"
             "“Criar planilha modelo…” gera um exemplo para você preencher.", None),
            ("Confira cada documento", "O OCR sugere o NOME e o TIPO. Confira, corrija se precisar e clique em Renomear.\n\n"
             "Em “Tipos de documento e regras” você escolhe os sufixos (ATESTADO, DECLARAÇÃO…) e pode dar uma regra a cada um, "
             "ex.: atestado or medico — o programa escolhe sozinho, e você ainda troca à mão.", None),
            ("Teclas e segurança", "Enter confirma · Esc pula · F5 lê o OCR de novo · PgUp/PgDn muda a página · roda do mouse dá zoom.\n\n"
             "Nada é renomeado até o fim: no último arquivo o programa pergunta e só então renomeia e envia. "
             "Repetidos viram II, III… e há “Desfazer”.", None),
            ("Deixe do seu jeito", "🎨 Visual: 12 temas e zoom de 75% a 150%.\n"
             "ℹ Versão › Outros programas: instala o Central PDF e atualiza tudo.\n\n"
             "Para ver este tutorial de novo: ❓ Tutorial (aqui em cima) ou menu Ajuda.", None),
        ]
        _tema.dialogo_tutorial(self.root, "Tutorial — Renomear Docs", passos, chave="renomear_docs")

    def _abrir_visual(self):
        _tema.dialogo_visual(self.root, antes_de_reiniciar=self._save_json, pode_reiniciar=self._pode_reiniciar_visual)

    def _pode_reiniciar_visual(self) -> bool:
        if getattr(self, "_fila_envio", None):
            return messagebox.askyesno("Trocar o visual",
                "Há arquivos já conferidos que ainda NÃO foram enviados.\nTrocar o visual reinicia o programa e essa fila se perde.\n\nContinuar?",
                parent=self.root)
        return True

    def _atualizar_ocr_status(self):
        if TESSERACT_OK:
            self._sv_ocr_status.set(
                f"✅ Pronto  ·  {TESSERACT_CAMINHO or '(no PATH do sistema)'}")
        elif not PYTESSERACT_OK:
            self._sv_ocr_status.set(
                "⚠ Biblioteca não instalada.\nRode:  pip install pytesseract")
        else:
            self._sv_ocr_status.set(
                "⚠ Tesseract (o programa) não foi encontrado no computador.\n"
                "O pacote Python 'pytesseract' precisa do programa Tesseract instalado.\n"
                "Baixe em: https://github.com/UB-Mannheim/tesseract/wiki  (Windows)\n"
                "Depois clique em 'Configurar' e aponte o tesseract.exe.")
        self._pintar_chips()

    def _atualizar_poppler_status(self):
        if POPPLER_OK:
            self._sv_poppler_status.set(
                f"✅ Pronto  ·  {POPPLER_CAMINHO or '(no PATH do sistema)'}")
        elif not PDF2IMG_OK:
            self._sv_poppler_status.set(
                "⚠ Biblioteca não instalada.\nRode:  pip install pdf2image")
        else:
            self._sv_poppler_status.set(
                "⚠ Poppler não foi encontrado no computador.\n"
                "Sem ele, PDFs escaneados (sem texto digital) não podem virar imagem para o OCR ler.\n"
                "Windows → baixe em: https://github.com/oschwartz10612/poppler-windows/releases\n"
                "  (baixe o .zip, extraia em algum lugar fixo, ex: C:\\poppler)\n"
                "Depois clique em 'Configurar caminho do Poppler' e aponte para a pasta\n"
                "'Library\\bin' (ou 'bin') dentro da pasta onde você extraiu, ou para o\n"
                "arquivo pdftoppm.exe diretamente.\n"
                "Linux → sudo apt install poppler-utils   |   Mac → brew install poppler")
        self._pintar_chips()

    def _configurar_tesseract(self):
        if not PYTESSERACT_OK:
            messagebox.showwarning("Biblioteca ausente",
                "Instale primeiro:\n\npip install pytesseract")
            return
        path = filedialog.askopenfilename(
            title="Selecione o arquivo tesseract.exe (ou binário 'tesseract')",
            filetypes=[("Executável", "tesseract.exe;tesseract"), ("Todos os arquivos", "*.*")])
        if not path:
            return
        if _testar_tesseract(path):
            messagebox.showinfo("✅ Sucesso", "Tesseract configurado e funcionando!")
            self._save_json()
        else:
            messagebox.showerror("❌ Não funcionou",
                "Esse arquivo não parece ser um Tesseract válido.\n"
                "Verifique se selecionou o tesseract.exe correto.")
        self._atualizar_ocr_status()

    def _configurar_poppler(self):
        if not PDF2IMG_OK:
            messagebox.showwarning("Biblioteca ausente",
                "Instale primeiro:\n\npip install pdf2image")
            return
        # Deixa escolher tanto a pasta 'bin' quanto o pdftoppm.exe direto
        resp = messagebox.askyesno(
            "Configurar Poppler",
            "Você vai selecionar a pasta do Poppler.\n\n"
            "Clique SIM para escolher a PASTA (ex: '...\\poppler\\Library\\bin').\n"
            "Clique NÃO para escolher o ARQUIVO pdftoppm.exe diretamente.")
        if resp:
            path = filedialog.askdirectory(title="Selecione a pasta 'bin' do Poppler")
        else:
            path = filedialog.askopenfilename(
                title="Selecione o arquivo pdftoppm.exe",
                filetypes=[("Executável", "pdftoppm.exe;pdftoppm"), ("Todos os arquivos", "*.*")])
        if not path:
            return
        if _testar_poppler(path):
            messagebox.showinfo("✅ Sucesso", "Poppler configurado e funcionando!")
            self._save_json()
        else:
            messagebox.showerror("❌ Não funcionou",
                f"Não encontrei '{_POPPLER_EXE_NOME}' nesse local.\n"
                "Verifique se selecionou a pasta 'bin' correta (ou o pdftoppm.exe).")
        self._atualizar_poppler_status()

    def _atualizar_badges(self):
        p = self.var_pasta.get().strip()
        if not p:
            self._sv_pasta_ok.set("  Nenhuma pasta escolhida — tudo bem: você pode arrastar os arquivos para a janela depois")
        elif os.path.isfile(p):
            ok = Path(p).suffix.lower() in SUPPORTED
            self._sv_pasta_ok.set("  ✅ 1 arquivo escolhido (só ele será processado)" if ok
                                  else "  ⚠ Tipo de arquivo não suportado (use PDF/JPG/PNG)")
        elif not os.path.isdir(p):
            self._sv_pasta_ok.set("  ⚠ Pasta não encontrada")
        else:
            n = sum(1 for f in Path(p).iterdir()
                    if f.is_file() and f.suffix.lower() in SUPPORTED)
            self._sv_pasta_ok.set(f"  ✅ {n} arquivo(s) encontrado(s)")
        self._sv_ativos_ok.set(self._badge_excel(self.var_ativos.get().strip()))
        self._sv_deslig_ok.set(self._badge_excel(self.var_deslig.get().strip()))

        if hasattr(self, "_sv_rede_ok"):
            p_rede = self.var_pasta_rede.get().strip()
            if not self.var_copiar_rede_ativo.get():
                self._sv_rede_ok.set("  ⏸ Desativada (checkbox 'Ativada' desligado)")
            elif not p_rede:
                self._sv_rede_ok.set("  Não configurada (cópia para rede desativada)")
            elif not os.path.isdir(p_rede):
                self._sv_rede_ok.set("  ⚠ Pasta não encontrada / sem acesso no momento")
            else:
                self._sv_rede_ok.set("  ✅ Pasta de rede acessível")
        self._pintar_chips()

    def _badge_excel(self, path: str) -> str:
        if not path:
            return "  Não selecionado (opcional)"
        if not os.path.isfile(path):
            return "  ⚠ Arquivo não encontrado"
        if not PANDAS_OK:
            return "  ⚠ Instale pandas: pip install pandas openpyxl"
        try:
            df = caminhos.ler_tabela(path)                      # .xlsx ou .csv (BASE ATIVOS E INATIVOS.csv: ';' e cp1252)
            col = caminhos.colunas_base(df).get("nome")
            if col is not None:
                n = df[col].dropna().shape[0]
                tem_re = _coluna_registro(df) is not None
                return (f"  ✅ Coluna NOME encontrada — {n} nome(s)  ·  "
                        + ("com NÚMERO DE REGISTRO" if tem_re else "sem número de registro (o campo de registro não aparece)"))
            else:
                return f"  ⚠ Coluna NOME não encontrada (colunas: {', '.join(str(c) for c in list(df.columns)[:6])})"
        except Exception as e:
            return f"  ⚠ Erro: {e}"

    def _salvar_cfg(self):
        if self._save_json():
            self._sv_aviso.set("✅ Configuração salva em config.json")

    # ══════════════════════════════════════════════════════════════════════════
    # Leitura das bases e validação
    # ══════════════════════════════════════════════════════════════════════════

    def _arquivos_suportados(self, caminhos) -> list:
        """Caminhos soltos/escolhidos (arquivos ou pastas) → só PDF/JPG/PNG, sem repetir. Pasta: os arquivos de dentro dela."""
        achados = []
        for c in caminhos:
            c = os.path.normpath(c)
            if os.path.isdir(c):
                try:
                    achados += [str(p) for p in sorted(Path(c).iterdir()) if p.is_file() and p.suffix.lower() in SUPPORTED]
                except OSError:
                    pass
            elif os.path.isfile(c) and Path(c).suffix.lower() in SUPPORTED:
                achados.append(c)
        vistos, saida = set(), []
        for f in achados:
            k = os.path.normcase(os.path.abspath(f))
            if k not in vistos:
                vistos.add(k)
                saida.append(f)
        return saida

    def _rodar(self, extras=None):
        """Começa a conferência. A pasta é opcional: sem arquivos a tela abre vazia e você arrasta os documentos para a janela.
        `extras` = arquivos arrastados (valem no lugar da pasta)."""
        pasta  = self.var_pasta.get().strip()
        ativos = self.var_ativos.get().strip()
        deslig = self.var_deslig.get().strip()

        arquivo_unico = pasta if (pasta and os.path.isfile(pasta)) else None
        if arquivo_unico:
            pasta = os.path.dirname(arquivo_unico)
        if extras is None and pasta and not os.path.isdir(pasta):
            self._sv_aviso.set(f"❌ Pasta não encontrada: {pasta}")
            return

        self._save_json()

        self.todos_nomes = []
        self._re_por_nome = {}
        avisos = []
        if ativos:
            nomes, re_map, err = self._ler_excel(ativos, "Ativos")
            if err: avisos.append(err)
            else:
                self.todos_nomes.extend(nomes)
                self._re_por_nome.update(re_map)
        if deslig:
            nomes, re_map, err = self._ler_excel(deslig, "Desligados")
            if err: avisos.append(err)
            else:
                self.todos_nomes.extend(nomes)
                self._re_por_nome.update(re_map)

        if avisos:
            if not messagebox.askyesno("Aviso nas planilhas",
                    "\n".join(avisos) + "\n\nContinuar mesmo assim?"):
                return

        self.todos_nomes = sorted(set(self.todos_nomes))
        # Mapa nome_normalizado -> nome_original, para comparar ignorando acentos
        self._nomes_norm_map = {_normalizar(n): n for n in self.todos_nomes}

        if extras is not None:
            self.files = self._arquivos_suportados(extras)
        elif arquivo_unico:
            self.files = self._arquivos_suportados([arquivo_unico])
        elif pasta:
            self.files = [str(p) for p in sorted(Path(pasta).iterdir()) if p.is_file() and p.suffix.lower() in SUPPORTED]
        else:
            self.files = []

        self.idx = self.renomeados = self.pulados = 0
        self._pilha_undo = []     # [(tipo, idx, item)] — permite desfazer em sequência
        self._fila_envio = []
        self._tela_processar()

    # ── arrastar e soltar / adicionar arquivos ──
    def _na_tela_processar(self) -> bool:
        try:
            return bool(getattr(self, "viewer", None) is not None and self.viewer.winfo_exists())
        except Exception:
            return False

    def _soltou_caminhos(self, caminhos):
        """Arquivos (ou pastas) soltos na janela: na tela de conferência entram na fila; na de configuração iniciam o lote."""
        arqs = self._arquivos_suportados(caminhos)
        if not arqs:
            messagebox.showinfo("Arquivos", "Não encontrei PDF, JPG ou PNG no que foi solto.", parent=self.root)
            return
        if self._na_tela_processar():
            self._adicionar_arquivos(arqs)
        else:
            self._rodar(extras=arqs)

    def _escolher_arquivos(self):
        caminhos = filedialog.askopenfilenames(
            title="Adicionar arquivos para conferir",
            filetypes=[("PDF e imagens", "*.pdf *.jpg *.jpeg *.png"), ("Todos", "*.*")])
        if caminhos:
            self._soltou_caminhos(list(caminhos))

    def _adicionar_arquivos(self, arqs: list):
        existentes = {os.path.normcase(os.path.abspath(f)) for f in self.files}
        novos = [a for a in arqs if os.path.normcase(os.path.abspath(a)) not in existentes]
        if not novos:
            self.lbl_ocr.config(text="ℹ Esses arquivos já estavam na lista.", fg=FG2)
            return
        estava_vazio = self.idx >= len(self.files)
        self.files.extend(novos)
        self._ev(f"📥 adicionados {len(novos)} arquivo(s)")
        self._update_prog()
        if estava_vazio:
            self._exibir_atual()
        else:
            self.lbl_ocr.config(text=f"📥 {len(novos)} arquivo(s) adicionado(s) à fila.", fg=GRN)
            self._prefetch_proximo()

    def _mostrar_vazio(self):
        """Tela de conferência sem nenhum arquivo ainda: convida a arrastar."""
        self._update_prog()
        self._img_atual = None
        self._nome_editado = False
        self.var_nome.set("")
        self.var_re.set("")
        self.lbl_arquivo.config(text="  📥  Nenhum arquivo ainda")
        self.lbl_ocr.config(text="Arraste PDFs ou fotos para a janela, ou use “Adicionar arquivos…” no topo.", fg=FG2)
        self._update_stats()
        self._mostrar_msg_visualizador("📥\n\nArraste aqui os PDFs ou fotos\n(ou clique aqui para escolher)")

    def _ler_excel(self, path: str, label: str):
        if not PANDAS_OK:
            return [], {}, f"{label}: pip install pandas openpyxl"
        try:
            df = caminhos.ler_tabela(path)                      # .xlsx ou .csv (BASE ATIVOS E INATIVOS.csv: ';' e cp1252)
            col_map = {str(c).strip().upper(): c for c in df.columns}
            base_cols = caminhos.colunas_base(df)
            if NOME_COL in col_map:
                col = col_map[NOME_COL]
            elif base_cols.get("nome") is not None:             # ex.: "Nome Funcionário"
                col = base_cols["nome"]
            else:
                col = None
                for c in df.columns:
                    s = df[c].dropna().astype(str)
                    if s.str.match(r"[A-Za-zÀ-ÿ]").mean() > 0.5:
                        col = c
                        break
                if col is None:
                    return [], {}, f"{label}: coluna NOME não encontrada"
            nomes = sorted({
                str(v).strip().upper()
                for v in df[col].dropna()
                if str(v).strip() and len(str(v).strip()) > 1
            })
            if NOME_COL not in col_map and base_cols.get("nome") is None:
                titulo = str(col).strip()              # planilha só de nomes e sem cabeçalho: o 1º nome virou título da coluna
                if " " in titulo and not titulo.lower().startswith("unnamed") and AN.pontuar_nome(titulo) >= 2.0:
                    nomes = sorted(set(nomes) | {titulo.upper()})

            # Coluna de RE/registro (opcional) — mapeia nome (normalizado) -> RE
            re_map = {}
            col_re = _coluna_registro(df, base_cols)
            if col_re is not None:
                for _, row in df[[col, col_re]].dropna(subset=[col]).iterrows():
                    nome_v = str(row[col]).strip().upper()
                    re_v   = str(row[col_re]).strip()
                    if nome_v and re_v and re_v.lower() != "nan":
                        re_map[_normalizar(nome_v)] = re_v

            return nomes, re_map, ""
        except Exception as e:
            return [], {}, f"{label}: {e}"

    # ══════════════════════════════════════════════════════════════════════════
    # TELA 2 — Processamento
    # ══════════════════════════════════════════════════════════════════════════

    def _tela_processar(self):
        for w in self.root.winfo_children():
            w.destroy()
        self.root.unbind_all("<MouseWheel>")
        self.root.geometry(_tema.tam_janela(self.root, 1150, 780))
        self.root.minsize(*_tema.caber(self.root, 900, 600))

        hdr = tk.Frame(self.root, bg=PANEL)
        hdr.pack(fill="x")
        Botao(hdr, text="←  Configuração", command=self._tela_config, bg=PANEL).pack(side="left", padx=(12, 4), pady=10)
        tk.Label(hdr, text="Renomear Docs", font=("Segoe UI", 13, "bold"), bg=PANEL, fg=FG).pack(side="left", padx=8)

        def _chip(txt):
            tk.Label(hdr, text=txt, font=("Segoe UI", 8), bg=BG, fg=FG2, padx=8, pady=2).pack(side="left", padx=(6, 0))
        _chip(f"👥 {len(self.todos_nomes)} nomes" if self.todos_nomes else "👥 sem base de nomes (OCR livre)")
        qual_atual = QUALIDADE_PRESETS.get(self.var_ocr_qualidade.get(), QUALIDADE_PRESETS[QUALIDADE_PADRAO])
        _chip(f"OCR: {qual_atual['label']}")
        if self.var_pasta_rede.get().strip():
            _chip("🌐 rede: ativa" if self.var_copiar_rede_ativo.get() else "🌐 rede: desligada")

        Botao(hdr, text="📥  Adicionar arquivos…", command=self._escolher_arquivos).pack(side="right", padx=(0, 6), pady=10)
        self.lbl_prog = tk.Label(hdr, text="", font=("Segoe UI", 11, "bold"), bg=PANEL, fg=FG)
        self.lbl_prog.pack(side="right", padx=(8, 16))
        self.prog_bar = ttk.Progressbar(hdr, length=esc(150), maximum=max(1, len(self.files)), mode="determinate")
        self.prog_bar.pack(side="right", pady=14)
        tk.Frame(self.root, bg=BORDA, height=1).pack(fill="x")

        dica = tk.Label(self.root, bg=PANEL, fg=FG2, font=("Segoe UI", 8), anchor="w", padx=14, pady=4,
                        text="Enter confirma  ·  Esc pula  ·  ↑ ↓ escolhe o tipo  ·  PgUp / PgDn muda a página  ·  F5 relê o OCR  ·  "
                             "roda do mouse = zoom  ·  arraste arquivos para a janela para adicionar")
        dica.pack(side="bottom", fill="x")
        tk.Frame(self.root, bg=BORDA, height=1).pack(side="bottom", fill="x")

        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True, padx=10, pady=8)

        left = tk.Frame(body, bg=PANEL)
        left.pack(side="left", fill="both", expand=True, padx=(0, 8))
        left.pack_propagate(False)        # o painel da esquerda ocupa o que sobra; um texto longo do OCR não espreme o formulário

        # ── Visualizador com zoom e pan (Canvas) ───────────────────────────────
        self.viewer = tk.Canvas(left, bg=VISOR, highlightthickness=0, cursor="fleur")
        self.viewer.pack(fill="both", expand=True)
        self.viewer.create_text(20, 20, anchor="nw", text="📂  Aguardando arquivo…",
                                 fill=VISOR_TXT, font=("Segoe UI", 13), tags=("msg",))

        self.viewer.bind("<ButtonPress-1>",   self._on_canvas_press)
        self.viewer.bind("<B1-Motion>",       self._on_canvas_drag)
        self.viewer.bind("<ButtonRelease-1>", self._on_canvas_release)
        self.viewer.bind("<MouseWheel>",      self._on_wheel_zoom)   # Windows / Mac
        self.viewer.bind("<Button-4>",        lambda e: self._zoom_in())   # Linux scroll up
        self.viewer.bind("<Button-5>",        lambda e: self._zoom_out())  # Linux scroll down
        self.viewer.bind("<Double-Button-1>", lambda e: self._abrir_externo())
        self.viewer.bind("<Configure>",       lambda e: self._renderizar_visualizador())

        # navegação entre as páginas do PDF (só aparece quando o PDF tem mais de 1 página)
        self._nav_bar = tk.Frame(left, bg=PANEL)
        self.btn_pag_ant = Botao(self._nav_bar, text="◀ Página anterior  (PgUp)", font=("Segoe UI", 9, "bold"),
                                     bg=CARD, fg=FG, relief="flat", cursor="hand2", pady=4,
                                     command=lambda: self._ir_pagina(-1))
        self.btn_pag_ant.pack(side="left", padx=(8, 4), pady=4)
        self.lbl_pagina = tk.Label(self._nav_bar, text="Página 1 / 1", font=("Segoe UI", 10, "bold"), bg=PANEL, fg=FG)
        self.lbl_pagina.pack(side="left", expand=True)
        self.btn_pag_prox = Botao(self._nav_bar, text="Próxima página  (PgDn) ▶", font=("Segoe UI", 9, "bold"),
                                      bg=CARD, fg=FG, relief="flat", cursor="hand2", pady=4,
                                      command=lambda: self._ir_pagina(+1))
        self.btn_pag_prox.pack(side="right", padx=(4, 8), pady=4)

        self.lbl_arquivo = tk.Label(left, text="", bg=CARD, fg=FG,
                                     font=("Consolas", 9), anchor="w",
                                     padx=10, pady=4)
        self.lbl_arquivo.pack(fill="x")

        msg_bar = tk.Frame(left, bg=PANEL)           # a mensagem do OCR ocupa a largura toda (e quebra a linha); os botões ficam embaixo
        msg_bar.pack(fill="x")
        self.lbl_ocr = tk.Label(msg_bar, text="", bg=PANEL, fg=FG2, font=("Segoe UI", 9), anchor="w",
                                  padx=10, pady=4, justify="left", wraplength=esc(500))
        self.lbl_ocr.pack(side="left", fill="x", expand=True)
        msg_bar.bind("<Configure>", lambda e: self.lbl_ocr.config(wraplength=max(200, e.width - 24)))
        ocr_bar = tk.Frame(left, bg=PANEL)
        ocr_bar.pack(fill="x")

        Botao(ocr_bar, text="🔄 Reler OCR (F5)", font=("Segoe UI", 8),
                  bg=CARD, fg=FG, relief="flat", cursor="hand2",
                  command=self._reler_ocr
                  ).pack(side="right", padx=(8, 8))

        Botao(ocr_bar, text="↻", font=("Segoe UI", 12, "bold"),
                  bg=CARD, fg=FG, relief="flat", width=3, cursor="hand2",
                  command=lambda: self._girar(90)
                  ).pack(side="right", padx=(0, 4))
        self.lbl_rotacao = tk.Label(ocr_bar, text="0°", font=("Segoe UI", 9, "bold"),
                                     bg=PANEL, fg=FG, width=4)
        self.lbl_rotacao.pack(side="right")
        Botao(ocr_bar, text="↺", font=("Segoe UI", 12, "bold"),
                  bg=CARD, fg=FG, relief="flat", width=3, cursor="hand2",
                  command=lambda: self._girar(-90)
                  ).pack(side="right", padx=(4, 8))

        Botao(ocr_bar, text="🔍+", font=("Segoe UI", 10, "bold"),
                  bg=CARD, fg=FG, relief="flat", width=3, cursor="hand2",
                  command=self._zoom_in
                  ).pack(side="right", padx=(0, 4))
        self.lbl_zoom = tk.Label(ocr_bar, text="100%", font=("Segoe UI", 9, "bold"),
                                  bg=PANEL, fg=FG, width=5, cursor="hand2")
        self.lbl_zoom.pack(side="right")
        self.lbl_zoom.bind("<Button-1>", lambda e: self._zoom_reset())
        Botao(ocr_bar, text="🔍−", font=("Segoe UI", 10, "bold"),
                  bg=CARD, fg=FG, relief="flat", width=3, cursor="hand2",
                  command=self._zoom_out
                  ).pack(side="right", padx=(4, 0))

        right = tk.Frame(body, bg=BG, width=esc(370))
        right.pack(side="right", fill="y")
        right.pack_propagate(False)
        rodape = tk.Frame(right, bg=BG)                  # botões: ficam sempre à vista, mesmo com a janela baixa
        rodape.pack(side="bottom", fill="x")
        corpo = tk.Frame(right, bg=BG)
        corpo.pack(side="top", fill="both", expand=True)
        self._cv_direita = tk.Canvas(corpo, bg=BG, highlightthickness=0)
        sb = ttk.Scrollbar(corpo, orient="vertical", command=self._cv_direita.yview)
        self._cv_direita.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self._cv_direita.pack(side="left", fill="both", expand=True)
        interior = tk.Frame(self._cv_direita, bg=BG)
        janela = self._cv_direita.create_window((0, 0), window=interior, anchor="nw")
        interior.bind("<Configure>", lambda e: self._cv_direita.configure(scrollregion=self._cv_direita.bbox("all")))
        self._cv_direita.bind("<Configure>", lambda e: self._cv_direita.itemconfigure(janela, width=e.width))
        self._painel_direito = right
        self._montar_controles(interior, rodape)
        self.root.bind_all("<MouseWheel>", self._rolar_painel_direito, add="+")   # (esta tela faz unbind_all ao abrir)
        if not getattr(self, "_atalhos_ligados", False):     # (liga uma vez só)
            self.root.bind("<Escape>", self._tecla_esc)
            self.root.bind("<F5>", self._tecla_f5)
            self.root.bind("<Prior>", lambda e: self._tecla_pagina(-1))      # Page Up
            self.root.bind("<Next>", lambda e: self._tecla_pagina(+1))       # Page Down
            self._atalhos_ligados = True

        self.var_nome.trace_add("write", self._preview)
        self.var_tipo.trace_add("write", self._preview)
        self.var_tipo.trace_add("write", self._ao_mudar_tipo)
        self.var_re.trace_add("write", self._preview)
        self.var_usar_re.trace_add("write", self._preview)   # NOVO
        self.var_usar_data.trace_add("write", self._preview)
        self.var_data.trace_add("write", self._preview)

        self._exibir_atual()

    def _painel_ativo(self) -> bool:
        """True quando a tela de renomear está aberta (e não a de configuração / fim do lote)."""
        try:
            return bool(getattr(self, "viewer", None) is not None and self.viewer.winfo_exists()
                        and self.viewer.winfo_ismapped() and self.files and self.idx < len(self.files))
        except Exception:
            return False

    def _tecla_esc(self, event=None):
        """Esc = PULAR o arquivo (se a lista de sugestões estiver aberta, o 1º Esc só a fecha)."""
        if not self._painel_ativo():
            return None
        if self.lista_sug.winfo_ismapped():
            self._hide_sug()
        else:
            self._pular()
        return "break"

    def _tecla_f5(self, event=None):
        """F5 = reler o OCR do documento atual."""
        if not self._painel_ativo():
            return None
        self._reler_ocr()
        return "break"

    def _rolar_painel_direito(self, event):
        """Roda do mouse sobre o painel da direita rola o formulário (sobre a imagem continua sendo zoom)."""
        try:
            alvo = self.root.winfo_containing(event.x_root, event.y_root)
            painel = getattr(self, "_painel_direito", None)
            if alvo is None or painel is None or not str(alvo).startswith(str(painel)):
                return
            if str(alvo).startswith(str(self.lista_sug)):          # rolar a lista de sugestões não rola o painel
                return
            self._cv_direita.yview_scroll(int(-event.delta / 120), "units")
        except Exception:
            pass

    def _montar_controles(self, parent, rodape=None):
        rodape = rodape if rodape is not None else parent

        def sec(txt, top=14):
            tk.Label(parent, text=txt, font=("Segoe UI", 8, "bold"),
                     bg=BG, fg=FG2).pack(anchor="w", padx=12, pady=(top, 2))

        # NÚMERO DE REGISTRO: só aparece quando a planilha de nomes tem essa coluna (RE, matrícula, código…)
        self.bloco_registro = tk.Frame(parent, bg=BG)
        tk.Label(self.bloco_registro, text="NÚMERO DE REGISTRO", font=("Segoe UI", 8, "bold"), bg=BG, fg=FG2
                 ).pack(anchor="w", padx=12, pady=(6, 2))
        frm_re = tk.Frame(self.bloco_registro, bg=CARD)
        frm_re.pack(fill="x", padx=12)
        self.entry_re = Campo(frm_re, textvariable=self.var_re, font=("Segoe UI", 12))
        self.entry_re.pack(fill="x")
        self.entry_re.bind("<Return>", lambda e: (self.entry_nome.focus_set(), "break")[1])
        chk_re = tk.Frame(self.bloco_registro, bg=BG)
        chk_re.pack(fill="x", padx=12, pady=(4, 0))
        Marca(chk_re, text="Incluir o número de registro no nome do arquivo", variable=self.var_usar_re,
              command=self._save_json).pack(side="left")
        if self._re_por_nome:
            self.bloco_registro.pack(fill="x")

        # ── Data do atestado (opcional) ──
        frm_dt = tk.Frame(parent, bg=BG)
        frm_dt.pack(fill="x", padx=12, pady=(2, 0))
        Marca(frm_dt, text="Incluir data no nome:",
                       variable=self.var_usar_data,
                       font=("Segoe UI", 9), bg=BG, fg=FG,
                       selectcolor=CARD, activebackground=BG,
                       activeforeground=FG, cursor="hand2",
                       command=self._ao_alternar_data
                       ).pack(side="left")
        self.entry_data = Campo(frm_dt, textvariable=self.var_data, width=11,
                                   font=("Segoe UI", 10), bg=ENTRY, fg=FG,
                                   insertbackground=FG, relief="flat", bd=4,
                                   highlightthickness=0)
        self.entry_data.pack(side="left", padx=(4, 0))
        self.entry_data.bind("<Return>", lambda e: (self.entry_nome.focus_set(), "break")[1])
        Botao(frm_dt, text="Hoje", font=("Segoe UI", 8), bg=CARD, fg=FG,
                  relief="flat", cursor="hand2",
                  command=lambda: (self.var_data.set(date.today().strftime("%d/%m/%Y")),
                                   self.var_usar_data.set(True), self._ao_alternar_data())
                  ).pack(side="left", padx=(4, 0))
        tk.Label(frm_dt, text="dd/mm/aaaa", font=("Segoe UI", 8),
                 bg=BG, fg=FG2).pack(side="left", padx=(6, 0))
        self._ao_alternar_data()

        sec("NOME DA PESSOA")
        self.frm_nome = frm = tk.Frame(parent, bg=CARD)
        frm.pack(fill="x", padx=12)
        self.entry_nome = Campo(frm, textvariable=self.var_nome,
                                    font=("Segoe UI", 13), bg=ENTRY, fg=FG,
                                    insertbackground=FG, relief="flat",
                                    bd=7, highlightthickness=0)
        self.entry_nome.pack(fill="x")
        self.entry_nome.bind("<KeyRelease>", self._on_digitar)
        self.entry_nome.bind("<Return>",     self._enter_no_nome)
        self.entry_nome.bind("<Down>",       self._seta_baixo_no_nome)

        # Lista de sugestões: filha da coluna lateral (não do campinho pequeno,
        # para não ficar cortada) e exibida com place(in_=frm_nome) — flutua
        # logo abaixo do campo, sem empurrar o resto da tela para baixo.
        self.lista_sug = tk.Listbox(parent, bg=ENTRY, fg=FG,
                                     font=("Segoe UI", 10), height=5,
                                     relief="flat", bd=0, highlightthickness=0,
                                     selectbackground=ACC, selectforeground=ACC_TXT, exportselection=False)
        # Confirma a escolha só com Enter ou clique — navegar com as setas
        # apenas destaca o item, sem substituir o texto ainda.
        self.lista_sug.bind("<ButtonRelease-1>", self._pick_sug)
        self.lista_sug.bind("<Up>",              self._sug_up)
        self.lista_sug.bind("<Return>",          lambda e: self._pick_sug())

        self.bloco_achados = tk.Frame(parent, bg=BG)         # só aparece quando o documento tem mais de um nome possível
        self._achados_ocr = []
        sec("TIPO DE DOCUMENTO")
        self.frame_tipos = tk.Frame(parent, bg=BG, takefocus=1,
                                    highlightthickness=2, highlightbackground=BG,
                                    highlightcolor=ACC)
        self.frame_tipos.pack(fill="x", padx=12)
        self.frame_tipos.bind("<Up>",       lambda e: self._mover_tipo(-1))
        self.frame_tipos.bind("<Down>",     lambda e: self._mover_tipo(+1))
        self.frame_tipos.bind("<Return>",   lambda e: self._renomear())
        self.frame_tipos.bind("<KP_Enter>", lambda e: self._renomear())
        self.frame_tipos.bind("<Left>",     lambda e: self.entry_nome.focus_set())
        self.frame_tipos.bind("<Key>",      self._tecla_tipo)
        self._rebuild_tipos()
        self.lbl_tipo_auto = tk.Label(parent, text="", font=("Segoe UI", 8), bg=BG, fg=GRN, anchor="w", justify="left",
                                      wraplength=esc(330))
        self.lbl_tipo_auto.pack(fill="x", padx=12, pady=(2, 0))

        addf = tk.Frame(parent, bg=BG)
        addf.pack(fill="x", padx=12, pady=(6, 0))
        e_novo = Campo(addf, textvariable=self.var_novo_tipo,
                           font=("Segoe UI", 10), bg=ENTRY, fg=FG,
                           insertbackground=FG, relief="flat", bd=5,
                           highlightthickness=0)
        e_novo.pack(side="left", fill="x", expand=True)
        e_novo.bind("<Return>", lambda ev: self._adicionar_tipo())

        def _placeholder_in(ev):
            if self.var_novo_tipo.get() == "novo tipo…":
                self.var_novo_tipo.set("")
                e_novo.config(foreground=FG)
        def _placeholder_out(ev):
            if not self.var_novo_tipo.get().strip():
                self.var_novo_tipo.set("novo tipo…")
                e_novo.config(foreground=FG2)
        self.var_novo_tipo.set("novo tipo…")
        e_novo.config(foreground=FG2)
        e_novo.bind("<FocusIn>",  _placeholder_in)
        e_novo.bind("<FocusOut>", _placeholder_out)

        Botao(addf, text="+", font=("Segoe UI", 11, "bold"),
                  bg=CARD, fg=FG, relief="flat", width=3, cursor="hand2",
                  command=self._adicionar_tipo
                  ).pack(side="left", padx=(4, 0))

        Botao(parent, text="⚙  Gerenciar tipos…",
                  font=("Segoe UI", 8), bg=BG, fg=FG2,
                  relief="flat", bd=0, cursor="hand2",
                  command=self._personalizar_tipos
                  ).pack(anchor="w", padx=12, pady=(2, 0))

        sec("ARQUIVO DE SAÍDA")
        self.lbl_saida = tk.Label(parent, text="", font=("Consolas", 10, "bold"),
                                   bg=PANEL, fg=GRN, wraplength=esc(305),
                                   justify="left", anchor="w", padx=10, pady=8)
        self.lbl_saida.pack(fill="x", padx=12)

        self.lbl_stats = tk.Label(parent, text="", font=("Segoe UI", 9),
                                   bg=BG, fg=FG2)
        self.lbl_stats.pack(anchor="w", padx=12, pady=(6, 0))

        bar = tk.Frame(rodape, bg=BG)
        bar.pack(side="top", fill="x", padx=12, pady=(10, 6))
        self.btn_desfazer = Botao(rodape, text="↩  DESFAZER ÚLTIMA AÇÃO",
                                      font=("Segoe UI", 10), bg=PERIGO_BG, fg=FG,
                                      relief="flat", pady=6, cursor="hand2",
                                      command=self._desfazer_ultimo, state="disabled")
        self.btn_desfazer.pack(side="top", fill="x", padx=12, pady=(0, 10))
        Botao(bar, text="⏭  PULAR  (Esc)",
                  font=("Segoe UI", 11), bg=CARD, fg=FG,
                  relief="flat", pady=10, cursor="hand2",
                  command=self._pular
                  ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        Botao(bar, text="✅  RENOMEAR",
                  font=("Segoe UI", 11, "bold"), bg=DARK_GRN, fg=FG,
                  relief="flat", pady=10, cursor="hand2",
                  command=self._renomear
                  ).pack(side="right", fill="x", expand=True, padx=(4, 0))

    def _adicionar_tipo(self):
        novo = self.var_novo_tipo.get().strip().upper()
        if not novo or novo == "NOVO TIPO…":
            return
        if novo not in DOC_TYPES:
            DOC_TYPES.append(novo)
            self._rebuild_tipos()
            self._save_json()
        self.var_tipo.set(novo)
        self.var_novo_tipo.set("novo tipo…")
        self.entry_nome.focus_set()

    # ══════════════════════════════════════════════════════════════════════════
    # Exibição de arquivos
    # ══════════════════════════════════════════════════════════════════════════

    def _exibir_atual(self):
        if not self.files:
            self._mostrar_vazio()
            return
        if self.idx >= len(self.files):
            self._finalizar()
            return

        fpath = self.files[self.idx]

        self._update_prog()
        self.lbl_arquivo.config(text=f"  📄  {os.path.basename(fpath)}")
        self._update_stats()
        self.lista_sug.delete(0, tk.END)
        self._hide_sug()
        self._nome_editado = False
        self._rotacao = 0
        self._zoom = 1.0
        if hasattr(self, "lbl_rotacao"):
            self.lbl_rotacao.config(text="0°")
        if hasattr(self, "lbl_zoom"):
            self.lbl_zoom.config(text="100%")

        nome_arq = self._achar_nome_no_filename(os.path.basename(fpath))
        self.var_nome.set(nome_arq)
        self.var_re.set("")
        if nome_arq:
            self._autofill_re_para_nome(nome_arq)
        self._achados_ocr = []
        self._atualizar_achados("")
        self._tipo_manual = False
        self._aplicando_tipo = True
        try:
            if DOC_TYPES:
                self.var_tipo.set(DOC_TYPES[0])
        finally:
            self._aplicando_tipo = False
        try:
            self.lbl_tipo_auto.config(text="")
        except Exception:
            pass
        self._texto_ocr_atual = ""

        self._pagina = 0
        self._n_paginas = self._contar_paginas(fpath)
        self._atualizar_nav()

        self.root.update_idletasks()
        self._carregar_imagem_atual(fpath)
        self._iniciar_ocr(fpath)
        self._prefetch_proximo()

        self.entry_nome.focus_set()
        self.entry_nome.select_range(0, tk.END)

    def _prefetch_proximo(self):
        """Enquanto você confere o arquivo atual, já renderiza e lê (OCR) o PRÓXIMO
        em segundo plano; ao renomear, ele aparece na hora."""
        prox = self.idx + 1
        if prox >= len(self.files):
            return
        fpath = self.files[prox]
        qualidade = self.var_ocr_qualidade.get()
        if fpath in self._cache_render and (fpath, qualidade) in self._cache_ocr:
            return
        # guarda no máximo o próximo arquivo
        for k in [k for k in self._cache_render if k != fpath]:
            self._cache_render.pop(k, None)
        for k in [k for k in self._cache_ocr if k[0] != fpath]:
            self._cache_ocr.pop(k, None)

        def run():
            try:
                if Path(fpath).suffix.lower() == ".pdf" and PDF2IMG_OK and PIL_OK:
                    pgs = convert_from_path(fpath, first_page=1, last_page=1, dpi=150,
                                            poppler_path=(POPPLER_CAMINHO or None))
                    if pgs:
                        self._cache_render[fpath] = pgs[0]
                self._cache_ocr[(fpath, qualidade)] = self._extrair_texto(fpath, qualidade, 0, None)
            except Exception:
                pass

        threading.Thread(target=run, daemon=True).start()

    def _mostrar_msg_visualizador(self, texto: str, cor: str = VISOR_TXT):
        self.viewer.delete("all")
        cw = max(self.viewer.winfo_width(), 200)
        ch = max(self.viewer.winfo_height(), 200)
        self.viewer.create_text(cw // 2, ch // 2, text=texto, fill=cor,
                                 font=("Segoe UI", 13), justify="center",
                                 width=max(cw - 40, 100))

    def _carregar_imagem_atual(self, fpath: str):
        """Carrega o arquivo (imagem ou 1ª página de PDF) como PIL Image,
        já rotacionado conforme self._rotacao, e desenha no visualizador."""
        ext = Path(fpath).suffix.lower()
        self._img_atual = None

        if ext in {".jpg", ".jpeg", ".png"}:
            if not PIL_OK:
                self._mostrar_msg_visualizador(
                    "📷  Pillow não instalado\n\npip install Pillow")
                return
            try:
                img = Image.open(fpath)
                img.load()
                if self._rotacao:
                    img = img.rotate(-self._rotacao, expand=True)
                self._img_atual = img
            except Exception as e:
                self._mostrar_msg_visualizador(f"⚠  Erro: {e}", "#fca5a5")
                return

        elif ext == ".pdf":
            if PDF2IMG_OK and PIL_OK:
                try:
                    img = self._cache_render.pop(fpath, None) if self._pagina == 0 else None   # 1ª página já pré-carregada?
                    if img is None:
                        pgs = convert_from_path(fpath, first_page=self._pagina + 1, last_page=self._pagina + 1, dpi=150,
                                                poppler_path=(POPPLER_CAMINHO or None))
                        img = pgs[0] if pgs else None
                    if img is not None:
                        if self._rotacao:
                            img = img.rotate(-self._rotacao, expand=True)
                        self._img_atual = img
                except Exception:
                    pass
            if self._img_atual is None:
                self._mostrar_msg_visualizador(
                    "📕  PDF\n\n(abrindo no visualizador padrão…)\n\nClique duas vezes para reabrir")
                self._abrir_arquivo(fpath)
                return
        else:
            self._mostrar_msg_visualizador("Formato não suportado para pré-visualização")
            return

        self._renderizar_visualizador()

    def _renderizar_visualizador(self):
        """Redesenha a imagem atual no canvas, aplicando zoom e centralizando."""
        if self._img_atual is None:
            if not self.files:
                self._mostrar_msg_visualizador("📥\n\nArraste aqui os PDFs ou fotos\n(ou clique aqui para escolher)")
            return
        try:
            cw = max(self.viewer.winfo_width(), 50)
            ch = max(self.viewer.winfo_height(), 50)
            iw, ih = self._img_atual.size
            if iw <= 0 or ih <= 0:
                return

            fit_scale = min(cw / iw, ch / ih)
            if fit_scale <= 0:
                fit_scale = 1.0
            escala = fit_scale * self._zoom

            new_w = max(1, int(iw * escala))
            new_h = max(1, int(ih * escala))

            maior_lado = max(new_w, new_h)
            if maior_lado > ZOOM_MAX_DIM:
                cap = ZOOM_MAX_DIM / maior_lado
                new_w = max(1, int(new_w * cap))
                new_h = max(1, int(new_h * cap))

            img_r = self._img_atual.resize((new_w, new_h), Image.LANCZOS)
            photo = ImageTk.PhotoImage(img_r)
            self._photo = photo  # mantém referência viva

            self.viewer.delete("all")
            self.viewer.configure(scrollregion=(0, 0, new_w, new_h))

            x = max((cw - new_w) // 2, 0)
            y = max((ch - new_h) // 2, 0)
            self.viewer.create_image(x, y, anchor="nw", image=photo)

            # Guarda a escala EFETIVA (pode ter sido reduzida pelo limite
            # ZOOM_MAX_DIM) e o deslocamento — usados para descobrir qual
            # trecho da imagem original está visível na tela (para o
            # "Reler OCR" considerar só a área ampliada).
            self._render_info = (x, y, new_w / iw if iw else 1.0)
        except Exception:
            pass

    # ── Zoom ───────────────────────────────────────────────────────────────────

    def _zoom_in(self):
        self._zoom = min(self._zoom * ZOOM_PASSO, ZOOM_MAX)
        self._atualizar_label_zoom()
        self._renderizar_visualizador()

    def _zoom_out(self):
        self._zoom = max(self._zoom / ZOOM_PASSO, ZOOM_MIN)
        self._atualizar_label_zoom()
        self._renderizar_visualizador()

    def _zoom_reset(self):
        self._zoom = 1.0
        self._atualizar_label_zoom()
        self._renderizar_visualizador()

    def _atualizar_label_zoom(self):
        if hasattr(self, "lbl_zoom"):
            self.lbl_zoom.config(text=f"{int(round(self._zoom * 100))}%")

    def _on_wheel_zoom(self, event):
        if event.delta > 0:
            self._zoom_in()
        else:
            self._zoom_out()

    # ── Pan (arrastar) ───────────────────────────────────────────────────────

    def _on_canvas_press(self, event):
        self.viewer.scan_mark(event.x, event.y)
        self._drag_inicio = (event.x, event.y)
        self._arrastou = False

    def _on_canvas_drag(self, event):
        self.viewer.scan_dragto(event.x, event.y, gain=1)
        if self._drag_inicio:
            dx = abs(event.x - self._drag_inicio[0])
            dy = abs(event.y - self._drag_inicio[1])
            if dx > 3 or dy > 3:
                self._arrastou = True

    def _on_canvas_release(self, event):
        # Clique simples (sem arrastar): com a lista vazia, abre a escolha de arquivos;
        # duplo-clique abre o arquivo externamente (ver bind <Double-Button-1>).
        sem_arrasto = not self._arrastou
        self._drag_inicio = None
        if sem_arrasto and not self.files:
            self._escolher_arquivos()

    # ── Páginas do PDF ────────────────────────────────────────────────────────

    def _contar_paginas(self, fpath: str) -> int:
        if Path(fpath).suffix.lower() != ".pdf":
            return 1
        try:
            if PYPDF_OK:
                return max(1, len(PdfReader(fpath).pages))
        except Exception:
            pass
        try:
            if PDFPLUMBER_OK:
                with pdfplumber.open(fpath) as pdf:
                    return max(1, len(pdf.pages))
        except Exception:
            pass
        try:
            if PDF2IMG_OK:
                from pdf2image import pdfinfo_from_path
                return max(1, int(pdfinfo_from_path(fpath, poppler_path=(POPPLER_CAMINHO or None))["Pages"]))
        except Exception:
            pass
        return 1

    def _atualizar_nav(self):
        """Mostra/esconde a barra de páginas e atualiza o texto e os botões."""
        try:
            if self._n_paginas > 1:
                self.lbl_pagina.config(text=f"Página {self._pagina + 1} / {self._n_paginas}")
                self.btn_pag_ant.config(state="normal" if self._pagina > 0 else "disabled")
                self.btn_pag_prox.config(state="normal" if self._pagina < self._n_paginas - 1 else "disabled")
                if not self._nav_bar.winfo_ismapped():
                    self._nav_bar.pack(fill="x", before=self.lbl_arquivo)
            elif self._nav_bar.winfo_ismapped():
                self._nav_bar.pack_forget()
        except Exception:
            pass

    def _ir_pagina(self, delta: int):
        """Vai para outra página do PDF e lê o nome nela (o OCR roda na página que está na tela)."""
        if self.idx >= len(self.files) or self._n_paginas <= 1:
            return
        nova = max(0, min(self._n_paginas - 1, self._pagina + delta))
        if nova == self._pagina:
            return
        self._pagina = nova
        self._nome_editado = False                  # deixa o OCR desta página preencher o nome
        self._atualizar_nav()
        self._carregar_imagem_atual(self.files[self.idx])
        self._iniciar_ocr(self.files[self.idx])

    def _tecla_pagina(self, delta: int):
        """PageUp / PageDown trocam a página do PDF (só na tela de renomear)."""
        if not self._painel_ativo() or self._n_paginas <= 1:
            return None
        self._ir_pagina(delta)
        return "break"

    def _abrir_externo(self):
        if self.idx < len(self.files):
            self._abrir_arquivo(self.files[self.idx])

    def _abrir_arquivo(self, path):
        try:
            s = platform.system()
            if s == "Windows":  os.startfile(path)
            elif s == "Darwin": subprocess.Popen(["open", path])
            else:               subprocess.Popen(["xdg-open", path])
        except Exception:
            pass

    # ══════════════════════════════════════════════════════════════════════════
    # Rotação de arquivos
    # ══════════════════════════════════════════════════════════════════════════

    def _girar(self, delta: int):
        """Gira a pré-visualização. A rotação só é aplicada de fato ao
        arquivo quando o usuário clica em RENOMEAR."""
        if self.idx >= len(self.files):
            return
        self._rotacao = (self._rotacao + delta) % 360
        self.lbl_rotacao.config(text=f"{self._rotacao}°")
        self._carregar_imagem_atual(self.files[self.idx])

    def _aplicar_rotacao_imagem(self, fpath: str, graus: int) -> bool:
        try:
            img = Image.open(fpath)
            img = img.rotate(-graus, expand=True)
            save_kwargs = {}
            if Path(fpath).suffix.lower() in {".jpg", ".jpeg"}:
                save_kwargs["quality"] = 95
            img.save(fpath, **save_kwargs)
            return True
        except Exception as e:
            messagebox.showerror("Erro ao girar imagem", str(e))
            return False

    def _aplicar_rotacao_pdf(self, fpath: str, graus: int) -> bool:
        if not PYPDF_OK:
            messagebox.showerror("Biblioteca ausente",
                "Para girar PDFs, instale:\n\npip install pypdf")
            return False
        try:
            reader = PdfReader(fpath)
            writer = PdfWriter()
            for page in reader.pages:
                page.rotate(graus % 360)
                writer.add_page(page)
            tmp = fpath + ".tmp"
            with open(tmp, "wb") as f:
                writer.write(f)
            os.replace(tmp, fpath)
            return True
        except Exception as e:
            messagebox.showerror("Erro ao girar PDF", str(e))
            return False

    # ══════════════════════════════════════════════════════════════════════════
    # OCR — leitura de texto do documento
    # ══════════════════════════════════════════════════════════════════════════

    def _calcular_crop_fracionario(self):
        """
        Descobre qual trecho da imagem está visível no visualizador agora
        (considerando zoom e arraste) e devolve como frações 0..1
        (esquerda, topo, direita, baixo) do tamanho total da imagem.
        Devolve None se não há zoom aplicado (nesse caso o documento
        inteiro já está visível, não há o que recortar).
        """
        if self._img_atual is None or self._zoom <= 1.0001:
            return None
        try:
            cw = self.viewer.winfo_width()
            ch = self.viewer.winfo_height()
            cx0 = self.viewer.canvasx(0)
            cy0 = self.viewer.canvasy(0)
            cx1 = self.viewer.canvasx(cw)
            cy1 = self.viewer.canvasy(ch)

            x, y, escala = self._render_info
            if escala <= 0:
                return None
            iw, ih = self._img_atual.size
            if iw <= 0 or ih <= 0:
                return None

            left   = (cx0 - x) / escala
            top    = (cy0 - y) / escala
            right  = (cx1 - x) / escala
            bottom = (cy1 - y) / escala

            left   = max(0, min(left, iw))
            top    = max(0, min(top, ih))
            right  = max(0, min(right, iw))
            bottom = max(0, min(bottom, ih))

            # Se a área visível é quase a imagem inteira, não vale a pena recortar
            if (right - left) > iw * 0.92 and (bottom - top) > ih * 0.92:
                return None
            # Área ínfima demais (provável erro) — ignora o recorte
            if (right - left) < iw * 0.02 or (bottom - top) < ih * 0.02:
                return None

            return (left / iw, top / ih, right / iw, bottom / ih)
        except Exception:
            return None

    def _reler_ocr(self):
        """Força uma nova leitura do documento atual, ignorando a trava de
        edição. Se a pré-visualização estiver com zoom aplicado, relê
        apenas a área atualmente visível na tela."""
        if self.idx >= len(self.files):
            return
        self._nome_editado = False
        crop = self._calcular_crop_fracionario()
        if crop:
            self.lbl_ocr.config(text="🔍 Relendo apenas a área ampliada…", fg=YEL)
        else:
            self.lbl_ocr.config(text="🔍 Relendo documento com OCR…", fg=YEL)
        self._iniciar_ocr(self.files[self.idx], crop=crop)

    def _iniciar_ocr(self, fpath: str, crop=None):
        token = object()
        self._ocr_token = token

        if not TESSERACT_OK and not PDFPLUMBER_OK:
            self.lbl_ocr.config(
                text="⚠ OCR indisponível — veja a tela de Configuração para instruções",
                fg=FG2)
            return

        qualidade = self.var_ocr_qualidade.get()   # lido na thread principal
        graus     = self._rotacao                  # rotação aplicada pelo usuário
        pagina    = self._pagina                   # página que está na tela
        if crop is None:
            self.lbl_ocr.config(text="🔍 Lendo documento com OCR…" if pagina == 0 else f"🔍 Lendo a página {pagina + 1} com OCR…", fg=YEL)

        def run():
            pronto = self._cache_ocr.pop((fpath, qualidade), None) if (crop is None and graus == 0 and pagina == 0) else None
            texto, diag = pronto if pronto is not None else self._extrair_texto(fpath, qualidade, graus, crop, pagina)
            if token is not self._ocr_token:
                return
            nome, status = self._identificar_nome(texto)
            try:
                self._achados_ocr = self._nomes_achados(texto)
            except Exception:
                self._achados_ocr = []
            self.root.after(0, lambda: self._aplicar_resultado_ocr(nome, status, texto, diag, token))

        threading.Thread(target=run, daemon=True).start()

    def _extrair_texto(self, fpath: str, qualidade: str = QUALIDADE_PADRAO, graus: int = 0, crop=None, pagina: int = 0):
        """
        Extrai texto do arquivo, aplicando o preset de precisão e a rotação
        escolhidas. Retorna (texto, diagnostico) — diagnostico é uma lista
        de mensagens explicando o que foi tentado e por que falhou, exibida
        ao usuário quando nada é encontrado (em vez de um erro genérico).
        """
        preset = QUALIDADE_PRESETS.get(qualidade, QUALIDADE_PRESETS[QUALIDADE_PADRAO])
        ext = Path(fpath).suffix.lower()
        diag = []

        if ext == ".pdf":
            # 1) PDF digital — extração nativa é sempre mais confiável, sem OCR
            #    (a rotação de tela não afeta o texto embutido do PDF).
            #    Pulado quando há um recorte manual: nesse caso o usuário
            #    pediu especificamente pra ler aquela área via OCR.
            if crop is None:
                if PDFPLUMBER_OK:
                    try:
                        with pdfplumber.open(fpath) as pdf:
                            partes = []
                            for pg in (pdf.pages[:3] if pagina == 0 else pdf.pages[pagina:pagina + 1]):   # 1ª: as 3 primeiras · outra: só a da tela
                                t = pg.extract_text()
                                if t:
                                    partes.append(t)
                            texto = "\n".join(partes)
                        if len(texto.strip()) > 30:
                            return texto, diag
                        if texto.strip():
                            diag.append(f"PDF nativo só tinha {len(texto.strip())} caractere(s) de texto embutido")
                        else:
                            diag.append("PDF não tem texto embutido (é uma imagem digitalizada)")
                    except Exception as e:
                        diag.append(f"erro ao ler texto nativo do PDF: {e}")
                else:
                    diag.append("pdfplumber não instalado (pip install pdfplumber)")

            # 2) PDF escaneado — renderiza na resolução do preset e faz OCR
            #    (com fallback automático de modo de leitura, ver _ocr_com_fallback)
            if not PDF2IMG_OK:
                diag.append("pdf2image não instalado — não é possível converter o PDF em imagem para OCR "
                             "(pip install pdf2image + Poppler no sistema)")
            elif not TESSERACT_OK:
                diag.append("Tesseract indisponível (veja a tela de Configuração)")
            elif not PIL_OK:
                diag.append("Pillow não instalado")
            else:
                try:
                    pgs = convert_from_path(fpath, first_page=pagina + 1, last_page=pagina + 1,
                                            dpi=preset["dpi"],
                                            poppler_path=(POPPLER_CAMINHO or None))
                    if not pgs:
                        diag.append("a conversão do PDF em imagem não retornou nenhuma página "
                                     "(verifique se o Poppler está instalado e no PATH)")
                    saidas = []
                    for p in pgs:
                        if graus:
                            p = p.rotate(-graus, expand=True)
                        if crop:
                            p = _aplicar_crop_fracionario(p, crop)
                        p = _redimensionar_se_pequena(p, preset["upscale_min"])
                        p = _preprocessar_imagem(p, preset["preprocess"])
                        saidas.append(_ocr_com_fallback(p, preset["psm"]))
                    texto = "\n".join(saidas)
                    if texto.strip():
                        return texto, diag
                    diag.append("Tesseract rodou (todos os modos de leitura) mas não retornou texto algum "
                                 "— a imagem pode estar em branco, ilegível ou o Poppler pode ter gerado "
                                 "uma página vazia/corrompida")
                except Exception as e:
                    diag.append(f"erro ao converter PDF em imagem / rodar OCR: {e}")

        elif ext in {".jpg", ".jpeg", ".png"}:
            if not TESSERACT_OK:
                diag.append("Tesseract indisponível (veja a tela de Configuração)")
            elif not PIL_OK:
                diag.append("Pillow não instalado")
            else:
                try:
                    img = Image.open(fpath)
                    if graus:
                        img = img.rotate(-graus, expand=True)
                    if crop:
                        img = _aplicar_crop_fracionario(img, crop)
                    img = _redimensionar_se_pequena(img, preset["upscale_min"])
                    img = _preprocessar_imagem(img, preset["preprocess"])
                    texto = _ocr_com_fallback(img, preset["psm"])
                    if texto.strip():
                        return texto, diag
                    diag.append("Tesseract rodou (todos os modos de leitura) mas não retornou texto algum "
                                 "— a imagem pode estar em branco, ilegível ou de resolução baixa demais")
                except Exception as e:
                    diag.append(f"erro ao rodar OCR na imagem: {e}")

        return "", diag

    def _identificar_nome(self, texto: str):
        """
        Tenta identificar o nome do paciente no texto do documento.
        Retorna (nome, status), onde status é:
          "confirmado" → achou e bate com um nome da base de dados
          "provavel"   → sem rótulo e sem base: o texto tem um nome que parece de pessoa (lista de nomes comuns)
          "extraido"   → achou o nome no documento (rótulo 'Nome:'), mas
                         ele NÃO está na base — usa mesmo assim, mas avisa
          "nada"       → não conseguiu achar nada
        """
        self._sugestoes_ocr = []
        self._nome_lido_ocr = ""
        if not texto.strip():
            return "", "nada"

        texto_norm = re.sub(r"\s+", " ", _normalizar(texto)).strip()
        candidato       = _extrair_nome_do_texto(texto)
        candidato_norm  = _normalizar(candidato) if candidato else ""
        comum, comum_pont = "", 0.0            # nome achado pela lista de nomes comuns (não precisa de rótulo nem de planilha)
        if self.var_nomes_comuns.get():
            _c = AN.candidatos_comuns(texto)
            if _c:
                comum, comum_pont = _c[0]
        comum_norm = _normalizar(comum) if comum else ""

        if self.todos_nomes:
            # 1) Compara o nome extraído do rótulo "Nome:" com a base, por palavras
            if candidato_norm:
                m = _match_por_tokens(candidato_norm, self._nomes_norm_map)
                if m:
                    return m, "confirmado"

            # 2) Fallback: procura qualquer nome da base como substring direta
            #    em todo o texto (cobre documentos sem o rótulo "Nome:")
            melhor_nome, melhor_score = "", 0
            for nome_norm, nome_original in self._nomes_norm_map.items():
                if nome_norm in texto_norm and len(nome_norm) > melhor_score:
                    melhor_score = len(nome_norm)
                    melhor_nome  = nome_original
            if melhor_nome:
                return melhor_nome, "confirmado"

            # 3) Fallback mais tolerante: compara por PALAVRAS contra o texto
            #    inteiro do documento (não só o trecho do rótulo "Nome:").
            #    Cobre documentos sem rótulo claro (ex: "...paciente FULANO DE
            #    TAL esteve...") e pequenas variações de grafia no nome do
            #    meio (ex: SOUZA no documento vs SOUSA na planilha) — exige
            #    que o primeiro e o último nome batam exatamente, então o
            #    risco de confundir pessoas diferentes continua baixo.
            m = _match_por_janelas(texto_norm, self._nomes_norm_map)
            if m:
                return m, "confirmado"

            # 3b) Nome comum achado no texto que bate com alguém da base
            if comum_norm:
                m = _match_por_tokens(comum_norm, self._nomes_norm_map)
                if m:
                    return m, "confirmado"

            # 4) Por SEMELHANÇA: tolera letras erradas do OCR (ex.: BOUZA → SOUZA).
            #    No nome lido do rótulo usa limiar normal; no texto inteiro (sem
            #    rótulo) é mais rígido para não confundir pessoas.
            if candidato_norm:
                m, alternativas = _match_aproximado(candidato_norm, self._nomes_norm_map, 0.8, 0.5)
                self._sugestoes_ocr = alternativas
                if m:
                    self._nome_lido_ocr = candidato_norm
                    return m, "aproximado"
                if not alternativas:
                    # afrouxa só para SUGERIR (nunca preenche sozinho)
                    _, alternativas = _match_aproximado(candidato_norm, self._nomes_norm_map, 0.7, 0.5)
                    self._sugestoes_ocr = alternativas
            else:
                m, alternativas = _match_aproximado_janelas(texto_norm, self._nomes_norm_map, 0.86, 0.75)
                self._sugestoes_ocr = alternativas
                if m:
                    self._nome_lido_ocr = ""
                    return m, "aproximado"

        # 5) Não achou na base — mas se leu um nome no rótulo, usa mesmo assim
        if candidato_norm:
            if comum_norm and AN.pontuar_nome(candidato) < 1.5 and comum_pont >= 3.5:
                return comum_norm, "provavel"          # o rótulo pegou algo que não parece nome; o nome comum é bem melhor
            return candidato_norm, "extraido"

        # 6) Sem rótulo e sem planilha: o nome que mais parece um nome de pessoa (lista de nomes comuns)
        if comum_norm:
            return comum_norm, "provavel"

        return "", "nada"

    def _aplicar_resultado_ocr(self, nome: str, status: str, texto: str, diag: list, token):
        if token is not self._ocr_token:
            return
        self._aplicar_tipo_por_regra(texto)
        self._atualizar_achados(nome)

        if nome and not self._nome_editado:
            self.var_nome.set(nome)
            self._autofill_re_para_nome(nome)
            sugestoes = [n for n in getattr(self, "_sugestoes_ocr", []) if n != nome]
            if status == "confirmado":
                self.lbl_ocr.config(text=f"🎯 OCR identificou: {nome}", fg=GRN)
            elif status == "aproximado":
                lido = getattr(self, "_nome_lido_ocr", "")
                extra = f" (lido: {lido})" if lido else ""
                self.lbl_ocr.config(
                    text=f"🎯 Nome parecido na base: {nome}{extra} — confira antes de salvar"
                         + ("  ·  ↓ outras opções" if sugestoes else ""),
                    fg=YEL)
                self._mostrar_sugestoes_ocr(sugestoes)
            elif status == "provavel":
                self.lbl_ocr.config(
                    text=f"👤 Nome provável no documento: {nome}  (reconhecido pela lista de nomes comuns — confira antes de salvar)",
                    fg=YEL)
            else:  # "extraido" — leu no documento mas não achou na base
                self.lbl_ocr.config(
                    text=f"📄 Nome lido no documento: {nome}  "
                         + ("(não encontrado na base — confira antes de salvar)" if self.todos_nomes else "(confira antes de salvar)")
                         + ("  ·  ↓ nomes parecidos" if sugestoes else ""),
                    fg=YEL)
                self._mostrar_sugestoes_ocr(sugestoes)
        elif nome:                       # o OCR achou, mas o usuário já estava digitando: não sobrescreve
            self.lbl_ocr.config(
                text=f"🎯 OCR achou “{nome}”, mas você já estava digitando e não troquei o campo — "
                     f"aperte F5 (Reler OCR) para preencher com ele.",
                fg=YEL)
        elif texto.strip():
            trecho = re.sub(r"\s+", " ", texto.strip())[:80]
            self.lbl_ocr.config(
                text=f'📝 OCR leu texto, mas não conseguiu identificar o nome: '
                     f'"{trecho}..."',
                fg=YEL)
        else:
            motivo = "; ".join(diag) if diag else "motivo desconhecido"
            self.lbl_ocr.config(
                text=f"❌ OCR: nenhum texto legível. Causa provável: {motivo}",
                fg=FG2)

    # ══════════════════════════════════════════════════════════════════════════
    # Autocompletar pelo nome do arquivo
    # ══════════════════════════════════════════════════════════════════════════

    def _achar_nome_no_filename(self, filename: str) -> str:
        if not self.todos_nomes:
            return AN.nome_do_arquivo(filename) if self.var_nomes_comuns.get() else ""
        stem = _normalizar(Path(filename).stem)
        for nome_norm, nome_original in self._nomes_norm_map.items():
            if nome_norm == stem or nome_norm in stem or stem in nome_norm:
                return nome_original
        palavras = [p for p in stem.split() if len(p) >= 3]
        for nome_norm, nome_original in self._nomes_norm_map.items():
            if any(p in nome_norm.split() for p in palavras):
                return nome_original
        return ""

    def _autofill_re_para_nome(self, nome: str):
        """Preenche o campo RE automaticamente se o nome tiver um RE
        cadastrado na planilha. Não sobrescreve se o usuário já digitou
        algo manualmente no campo RE."""
        if not nome or not self._re_por_nome:
            return
        re_val = self._re_por_nome.get(_normalizar(nome))
        if re_val:
            self.var_re.set(re_val)

    # Teclas que não devem disparar uma nova busca (só navegação/atalhos)
    _TECLAS_IGNORAR_BUSCA = {
        "Down", "Up", "Return", "KP_Enter", "Escape", "Tab",
        "Shift_L", "Shift_R", "Control_L", "Control_R",
        "Alt_L", "Alt_R", "Caps_Lock", "Left", "Right", "Home", "End",
        "Prior", "Next", "Insert", "Num_Lock", "Scroll_Lock", "Pause", "Menu",
        "Win_L", "Win_R", "Super_L", "Super_R", "ISO_Level3_Shift",
    }

    def _on_digitar(self, event=None):
        # Ignora teclas de navegação — sem isso, a seta ↓ reconstrói a
        # lista de sugestões logo depois de destacar um item, apagando
        # o destaque e fazendo o Enter não selecionar nada.
        # Teclas F1..F12 também: soltar o F5 (Reler OCR) com o foco no campo de
        # nome marcava o nome como "digitado à mão" e o resultado do OCR era descartado.
        ks = getattr(event, "keysym", None) if event is not None else None
        if ks in self._TECLAS_IGNORAR_BUSCA or (ks and re.fullmatch(r"F\d{1,2}", ks)):
            return

        self._nome_editado = True
        typed = _normalizar(self.var_nome.get().strip())
        if len(typed) < 2 or not self.todos_nomes:
            self._hide_sug()
            return
        matches = [orig for norm, orig in self._nomes_norm_map.items()
                   if typed in norm][:10]
        self.lista_sug.delete(0, tk.END)
        if matches:
            for m in matches:
                self.lista_sug.insert(tk.END, m)
            # place(in_=frm_nome) posiciona a lista logo abaixo do campo de
            # nome, mas como filha de 'parent' (não de frm) — assim ela tem
            # espaço de sobra pra aparecer e não fica cortada.
            self.lista_sug.place(in_=self.frm_nome, relx=0, rely=1, relwidth=1)
            self.lista_sug.lift()
        else:
            self._hide_sug()

    def _mostrar_sugestoes_ocr(self, nomes: list):
        """Deixa pronta a lista de nomes parecidos (abre com ↓ no campo de nome)."""
        self.lista_sug.delete(0, tk.END)
        self._sug_so_ocr = bool(nomes)
        for n in nomes:
            self.lista_sug.insert(tk.END, n)
        self._hide_sug()

    # ── Navegação só pelo teclado ────────────────────────────────────────────
    # Nome:  digite/ajuste → Enter (aceita; se houver sugestões abertas, pega a
    #        primeira) → vai para o TIPO → ↑/↓ escolhe → Enter confirma e
    #        passa para o próximo arquivo.   Esc no TIPO volta ao nome.
    def _enter_no_nome(self, event=None):
        if self.lista_sug.winfo_ismapped() and self.lista_sug.size():
            sel = self.lista_sug.curselection()
            self.lista_sug.selection_clear(0, tk.END)
            self.lista_sug.selection_set(sel[0] if sel else 0)
            self._pick_sug()
        else:
            self._hide_sug()
        self._ir_para_tipo()
        return "break"

    def _seta_baixo_no_nome(self, event=None):
        """↓ abre/foca a lista de sugestões; sem sugestões, vai direto ao TIPO."""
        if self.lista_sug.size():
            if not self.lista_sug.winfo_ismapped():
                self.lista_sug.place(in_=self.frm_nome, relx=0, rely=1, relwidth=1)
                self.lista_sug.lift()
            self._focar_lista()
        else:
            self._ir_para_tipo()
        return "break"

    def _ir_para_tipo(self):
        if DOC_TYPES and self.var_tipo.get() not in DOC_TYPES:
            self.var_tipo.set(DOC_TYPES[0])
        self.frame_tipos.focus_set()

    def _mover_tipo(self, passo: int):
        if not DOC_TYPES:
            return "break"
        try:
            i = DOC_TYPES.index(self.var_tipo.get())
        except ValueError:
            i = 0
        self.var_tipo.set(DOC_TYPES[(i + passo) % len(DOC_TYPES)])
        return "break"

    def _tecla_tipo(self, event):
        """1–9 escolhe o tipo pela posição na lista."""
        if event.char and event.char.isdigit():
            n = int(event.char) - 1
            if 0 <= n < len(DOC_TYPES):
                self.var_tipo.set(DOC_TYPES[n])
                return "break"

    def _pick_sug(self, event=None):
        sel = self.lista_sug.curselection()
        if sel:
            nome_escolhido = self.lista_sug.get(sel[0])
            self.var_nome.set(nome_escolhido)
            self._autofill_re_para_nome(nome_escolhido)
            self._nome_editado = True
        self._hide_sug()
        self.entry_nome.focus_set()

    def _hide_sug(self):
        self.lista_sug.place_forget()

    def _focar_lista(self, event=None):
        if self.lista_sug.size():
            self.lista_sug.focus_set()
            self.lista_sug.selection_clear(0, tk.END)
            self.lista_sug.selection_set(0)
            self.lista_sug.activate(0)

    def _sug_up(self, event=None):
        sel = self.lista_sug.curselection()
        if sel and sel[0] == 0:
            self.entry_nome.focus_set()

    # ══════════════════════════════════════════════════════════════════════════
    # Ações de renomeação
    # ══════════════════════════════════════════════════════════════════════════

    def _montar_base_nome(self, re_val: str, nome: str, tipo: str) -> str:
        """Monta o nome-base do arquivo: 'NOME - REGISTRO - TIPO' se houver número de registro
        preenchido E a caixa estiver marcada; senão, apenas 'NOME - TIPO'."""
        re_val = (re_val or "").strip()
        if re_val and self.var_usar_re.get() and self._re_por_nome:
            base = f"{nome} - {re_val} - {tipo}"
        else:
            base = f"{nome} - {tipo}"
        if self.var_usar_data.get():
            try:
                data = _normalizar_data(self.var_data.get())
            except ValueError:
                data = ""
            if data:
                base = f"{base} - {data}"
        return base

    def _ao_alternar_data(self):
        """Habilita/desabilita o campo de data conforme a caixa 'Incluir data'."""
        try:
            self.entry_data.config(state="normal" if self.var_usar_data.get() else "disabled")
        except Exception:
            pass
        self._save_json()

    def _pastas_para_numeral(self, pasta_local: str) -> list:
        """Pastas vasculhadas (com todas as subpastas) para decidir o numeral
        romano: a pasta principal de entrada e, se a cópia estiver ativa e
        acessível, a pasta de rede."""
        pastas = [pasta_local]
        pasta_rede = self.var_pasta_rede.get().strip()
        if (self.var_copiar_rede_ativo.get() and pasta_rede
                and os.path.isdir(pasta_rede)):
            pastas.append(pasta_rede)
        return pastas

    def _mover_para_processados(self, dst: str, pasta: str):
        """
        Move o arquivo já renomeado para uma subpasta local (ex: PROCESSADOS),
        para que ele NÃO seja lido de novo se o programa rodar outra vez
        nessa mesma pasta de entrada — isso evita que o arquivo seja
        reprocessado e copiado de novo pra rede (gerando II, III... à toa).
        """
        subpasta_nome = self.var_subpasta_processados.get().strip()
        if not subpasta_nome:
            return  # usuário desativou (deixou o campo vazio)

        subpasta = os.path.join(pasta, subpasta_nome)
        try:
            os.makedirs(subpasta, exist_ok=True)
            destino = os.path.join(subpasta, os.path.basename(dst))
            if os.path.exists(destino):
                # Nome já existe na subpasta local (raro) — evita sobrescrever
                n = 2
                base_stem = Path(dst).stem
                ext = Path(dst).suffix
                while os.path.exists(os.path.join(subpasta, f"{base_stem} ({n}){ext}")):
                    n += 1
                destino = os.path.join(subpasta, f"{base_stem} ({n}){ext}")
            shutil.move(dst, destino)
        except Exception as e:
            messagebox.showwarning(
                "Aviso",
                f"O arquivo foi renomeado (e copiado para a rede, se configurado),\n"
                f"mas não foi possível movê-lo para a subpasta '{subpasta_nome}':\n\n{e}\n\n"
                f"Ele continua na pasta de entrada — se você rodar o programa de novo\n"
                f"nessa pasta, ele pode ser processado outra vez.")

    def _ev(self, texto):
        """Linha no log em arquivo do lote (últimas 3 sessões ficam guardadas)."""
        if self._sessao:
            self._sessao.escrever(texto)

    def _renomear(self):
        """Confere o arquivo atual e o coloca na FILA. Nada é renomeado nem enviado agora: o envio para as
        pastas só acontece depois do último arquivo (ver _enviar_fila)."""
        self._renomear_impl()

    def _renomear_impl(self):
        if not self.files or self.idx >= len(self.files):
            return
        nome = self.var_nome.get().strip().upper()
        tipo = self.var_tipo.get()
        re_val = self.var_re.get().strip()
        if not nome:
            messagebox.showwarning("Nome obrigatório", "Informe o nome da pessoa.")
            self.entry_nome.focus_set()
            return
        if not tipo:
            messagebox.showwarning("Tipo obrigatório", "Selecione o tipo.")
            return

        if self.var_usar_data.get():
            try:
                data = _normalizar_data(self.var_data.get())
            except ValueError:
                data = ""
            if not data:
                messagebox.showwarning("Data inválida",
                    "Informe uma data válida (dd/mm/aaaa) ou desmarque “Incluir data no nome”.")
                self.entry_data.focus_set()
                return
            self.var_data.set(data.replace(".", "/"))

        src = self.files[self.idx]
        ext = Path(src).suffix
        base = self._montar_base_nome(re_val, nome, tipo)
        # se este mesmo arquivo já estava na fila (voltou para rever), o novo substitui o antigo — nunca duplica
        antigos = [i for i in self._fila_envio if os.path.normcase(i["src"]) == os.path.normcase(src)]
        for i in antigos:
            self._fila_envio.remove(i)
            self.renomeados = max(0, self.renomeados - 1)
        item = {"src": src, "ext": ext, "base": base, "nome": nome, "re": re_val, "tipo": tipo,
                "rot": self._rotacao % 360, "pag": self._pagina}
        self._fila_envio.append(item)
        self.renomeados += 1
        # o "desfazer" é registrado ANTES de avançar: ao conferir o último arquivo, o próximo passo já é a pergunta
        # do envio (que pode voltar atrás) e ela precisa enxergar esta conferência na pilha.
        self._pilha_undo.append(("renomeado", self.idx, item))
        self._atualizar_btn_desfazer()
        self._ev(f"📝 conferido: {os.path.basename(src)}  →  {base}{ext}   (registro {re_val or '-'} · {tipo})  [aguardando o envio]")
        self._proximo()

    def _enviar_item(self, item: dict):
        """Renomeia (com numeral romano se já existir), copia para a rede e move para PROCESSADOS.
        Devolve (ok, nome_final_ou_motivo)."""
        src, ext, base = item["src"], item["ext"], item["base"]
        if not os.path.exists(src):
            return False, "o arquivo não está mais na pasta"
        if item.get("rot"):
            ext_low = ext.lower()
            ok = True
            if ext_low in {".jpg", ".jpeg", ".png"}:
                ok = self._aplicar_rotacao_imagem(src, item["rot"])
            elif ext_low == ".pdf":
                ok = self._aplicar_rotacao_pdf(src, item["rot"])
            if not ok:
                return False, "não consegui girar o arquivo"
        pasta = str(Path(src).parent)
        # Numeral romano (II, III, IV…) conforme o que já existe na pasta principal, nas subpastas
        # (ex.: PROCESSADOS) e na pasta de rede — como os arquivos vão em sequência, o 2º já vê o 1º.
        nome_final = _proximo_nome_com_numeral(self._pastas_para_numeral(pasta), base, ext)
        dst = os.path.join(pasta, nome_final)
        if os.path.exists(dst) and os.path.abspath(dst) != os.path.abspath(src):
            n = 2
            while os.path.exists(os.path.join(pasta, f"{nome_final[:-len(ext)] if ext else nome_final} ({n}){ext}")):
                n += 1
            dst = os.path.join(pasta, f"{nome_final[:-len(ext)] if ext else nome_final} ({n}){ext}")
        try:
            os.rename(src, dst)
            self._ev(f"✓ {os.path.basename(src)}  →  {os.path.basename(dst)}   (registro {item['re'] or '-'} · {item['tipo']})")
            self._copiar_para_rede(item["re"], item["nome"], item["tipo"], ext, dst)
            self._mover_para_processados(dst, pasta)
            return True, os.path.basename(dst)
        except PermissionError:
            self._ev(f"❌ arquivo em uso: {os.path.basename(src)}")
            return False, "arquivo em uso (feche-o no visualizador)"
        except Exception as e:
            self._ev(f"❌ erro ao renomear {os.path.basename(src)}: {e}")
            return False, str(e)

    def _copiar_para_rede(self, re_val: str, nome: str, tipo: str, ext: str, src_path: str):
        if self._sem_rede:
            return  # o usuário já foi avisado, uma vez, de que a rede está indisponível
        if not self.var_copiar_rede_ativo.get():
            return  # usuário desligou o checkbox — não copia, mesmo com pasta configurada

        pasta_rede = self.var_pasta_rede.get().strip()
        if not pasta_rede:
            return  # cópia para rede desativada

        if not os.path.isdir(pasta_rede):
            messagebox.showwarning(
                "Pasta de rede indisponível",
                f"Não foi possível acessar:\n{pasta_rede}\n\n"
                "O arquivo foi renomeado localmente, mas NÃO foi copiado para a rede.")
            return

        # O nome (com numeral romano) já foi decidido ao renomear localmente,
        # considerando pasta principal, subpastas e rede — usa o mesmo aqui.
        destino = os.path.join(pasta_rede, os.path.basename(src_path))
        if os.path.exists(destino):
            stem, n = Path(src_path).stem, 2
            while os.path.exists(os.path.join(pasta_rede, f"{stem} ({n}){ext}")):
                n += 1
            destino = os.path.join(pasta_rede, f"{stem} ({n}){ext}")

        try:
            shutil.copy2(src_path, destino)
        except Exception as e:
            messagebox.showwarning(
                "Erro ao copiar para a rede",
                f"O arquivo foi renomeado localmente, mas houve um erro ao copiar "
                f"para a rede:\n\n{e}")

    def _pular(self):
        if not self.files or self.idx >= len(self.files):
            return
        self._ev(f"⏭ pulado: {os.path.basename(self.files[self.idx]) if self.idx < len(self.files) else ''}")
        self._pilha_undo.append(("pulado", self.idx, None))
        self.pulados += 1
        self._atualizar_btn_desfazer()
        self._proximo()

    def _atualizar_btn_desfazer(self):
        try:
            self.btn_desfazer.config(
                state="normal" if self._pilha_undo else "disabled",
                text=("↩  DESFAZER ÚLTIMA AÇÃO  (%d)" % len(self._pilha_undo)) if self._pilha_undo
                     else "↩  DESFAZER ÚLTIMA AÇÃO")
        except Exception:
            pass

    def _desfazer_ultimo(self):
        """Desfaz a última ação (conferir ou pular) e volta para aquele arquivo. Como nada foi enviado ainda,
        é só tirar da fila."""
        if not getattr(self, "_pilha_undo", None):
            return
        tipo, idx, item = self._pilha_undo[-1]
        if tipo == "renomeado":
            if item in self._fila_envio:
                self._fila_envio.remove(item)
            elif self._fila_envio:
                self._fila_envio.pop()
            self.renomeados = max(0, self.renomeados - 1)
        else:
            self.pulados = max(0, self.pulados - 1)
        self._pilha_undo.pop()
        self.idx = idx
        self._atualizar_btn_desfazer()
        self._exibir_atual()

    def _proximo(self):
        self.idx += 1
        self._exibir_atual()

    def _finalizar(self):
        if self._fila_envio:                 # depois do último arquivo: agora sim, envia tudo para as pastas
            self._enviar_fila()
            return
        self._ev(f"=== lote concluído: {self.renomeados} conferido(s), {self.pulados} pulado(s)")
        if self._sessao:
            self._sessao.fechar("lote concluído")
        messagebox.showinfo("🎉 Concluído!",
            f"Todos os arquivos processados!\n\n"
            f"✅ Conferidos: {self.renomeados}\n"
            f"⏭ Pulados:    {self.pulados}")
        self._tela_config()

    def _enviar_fila(self):
        itens = list(self._fila_envio)
        n = len(itens)
        if not messagebox.askyesno("Enviar para as pastas",
                f"Os {n} arquivo(s) foram conferidos e ainda NÃO foram enviados.\n\n"
                "Renomear e enviar agora para as pastas?\n\n"
                "Não = voltar ao último arquivo para revisar."):
            self._desfazer_ultimo()
            return
        self._sem_rede = False
        rede = self.var_pasta_rede.get().strip()
        if self.var_copiar_rede_ativo.get() and rede and not os.path.isdir(rede):
            if not messagebox.askyesno("Pasta de rede indisponível",
                    f"Não consegui acessar:\n{rede}\n\n"
                    "Enviar mesmo assim? Os arquivos serão renomeados e movidos só localmente, SEM cópia na rede."):
                self._desfazer_ultimo()
                return
            self._sem_rede = True

        # mesma pessoa + mesmo tipo (mesmo nome-base) em 2 ou mais arquivos: pergunta a ordem (1 2 3 4…)
        grupos = {}
        for it in itens:
            grupos.setdefault(it["base"].casefold(), []).append(it)
        ordenados = []
        for lista in grupos.values():
            if len(lista) > 1:
                lista = self._perguntar_ordem(lista)
                if lista is None:             # cancelou
                    self._desfazer_ultimo()
                    return
            ordenados.extend(lista)

        diario = Diario("Renomear Docs", ignorar=(str(CONFIG_PATH),)) if Diario else None
        feitos, erros = [], []
        with (diario.registrar() if diario else nullcontext()):
            for k, it in enumerate(ordenados, 1):
                try:
                    self.lbl_arquivo.config(text=f"  📤  Enviando {k}/{len(ordenados)}…  {os.path.basename(it['src'])}")
                    self.root.update_idletasks()
                except Exception:
                    pass
                ok, info = self._enviar_item(it)
                (feitos if ok else erros).append((os.path.basename(it["src"]), info))
        self._fila_envio = []
        self._sem_rede = False
        self._pilha_undo = []
        self._ev(f"=== envio concluído: {len(feitos)} enviado(s), {len(erros)} com erro, {self.pulados} pulado(s)")
        if self._sessao:
            self._sessao.fechar("lote concluído")
        desfazer = diario if (diario and diario.tem_o_que_desfazer()) else None
        self._dialogo_resumo_envio(feitos, erros, desfazer)
        self._tela_config()

    def _perguntar_ordem(self, itens: list):
        """Vários arquivos da mesma pessoa/tipo: mostra cada um e pergunta a ordem (1, 2, 3…).
        O nº 1 fica com o nome normal; o 2 vira «II», o 3 «III»… Devolve a lista na ordem escolhida, ou None (cancelou)."""
        n = len(itens)
        win = tk.Toplevel(self.root)
        win.title("Mesma pessoa — qual é a ordem?")
        win.configure(bg=BG)
        win.transient(self.root)
        win._fotos = []
        tk.Label(win, text=f"{n} arquivos da mesma pessoa e tipo:\n{itens[0]['base']}",
                 font=("Segoe UI", 12, "bold"), bg=BG, fg=FG, justify="left").pack(anchor="w", padx=16, pady=(14, 2))
        tk.Label(win, text="Defina a ORDEM de cada arquivo (1, 2, 3…). O nº 1 fica com o nome normal, "
                           "o 2 recebe «II», o 3 «III»…  Clique na miniatura para AMPLIAR (ou 🔍 Abrir no visualizador).",
                 font=("Segoe UI", 9), bg=BG, fg=FG2, wraplength=esc(760), justify="left").pack(anchor="w", padx=16, pady=(0, 6))
        corpo = tk.Frame(win, bg=BG)
        corpo.pack(padx=10, pady=4)
        vars_ = []
        for k, it in enumerate(itens):
            col = tk.Frame(corpo, bg=CARD, padx=8, pady=8)
            col.grid(row=k // 4, column=k % 4, padx=6, pady=6, sticky="n")
            foto = self._miniatura(it)
            if foto is not None:
                win._fotos.append(foto)
                lf = tk.Label(col, image=foto, bg=CARD, cursor="hand2")
                lf.pack()
                lf.bind("<Button-1>", lambda e, i=it: self._ampliar(i, win))
            else:
                tk.Label(col, text="(sem prévia)", bg=CARD, fg=FG2, width=24, height=8).pack()
            tk.Label(col, text=os.path.basename(it["src"]), font=("Consolas", 8), bg=CARD, fg=FG, wraplength=esc(190)).pack(pady=(4, 2))
            linha = tk.Frame(col, bg=CARD)
            linha.pack()
            tk.Label(linha, text="Ordem:", bg=CARD, fg=FG, font=("Segoe UI", 10, "bold")).pack(side="left")
            v = tk.StringVar(value=str(k + 1))
            vars_.append(v)
            tk.Spinbox(linha, from_=1, to=n, width=3, textvariable=v, font=("Segoe UI", 12, "bold"),
                       justify="center").pack(side="left", padx=4)
            Botao(col, text="🔍 Abrir", font=("Segoe UI", 8), bg=PANEL, fg=FG, relief="flat", cursor="hand2",
                      command=lambda p=it["src"]: self._abrir_arquivo(p)).pack(pady=(4, 0))
        resultado = {"v": None}

        def confirmar():
            try:
                ordens = [int(v.get()) for v in vars_]
            except ValueError:
                messagebox.showwarning("Ordem", "Use só números (1, 2, 3…).", parent=win)
                return
            if sorted(ordens) != list(range(1, n + 1)):
                messagebox.showwarning("Ordem", f"Cada arquivo precisa de um número diferente, de 1 a {n}.", parent=win)
                return
            resultado["v"] = [it for _o, it in sorted(zip(ordens, itens), key=lambda x: x[0])]
            win.destroy()
        rod = tk.Frame(win, bg=BG)
        rod.pack(fill="x", padx=16, pady=(6, 14))
        Botao(rod, text="✅  Confirmar ordem", font=("Segoe UI", 11, "bold"), bg=DARK_GRN, fg=FG, relief="flat",
                  padx=16, pady=8, cursor="hand2", command=confirmar).pack(side="right")
        Botao(rod, text="Cancelar (voltar)", font=("Segoe UI", 10), bg=PANEL, fg=FG2, relief="flat",
                  padx=12, pady=8, cursor="hand2", command=win.destroy).pack(side="right", padx=8)
        win.bind("<Return>", lambda e: confirmar())
        win.update_idletasks()
        try:
            win.geometry("+%d+%d" % (self.root.winfo_rootx() + 40, self.root.winfo_rooty() + 30))
        except Exception:
            pass
        win.grab_set()
        win.wait_window()
        return resultado["v"]

    def _miniatura(self, item: dict, caixa=(210, 290), dpi=60):
        """Miniatura (PhotoImage) da página do arquivo, com a rotação que você escolheu. None se não der."""
        if not PIL_OK:
            return None
        try:
            src, ext = item["src"], item["ext"].lower()
            if ext == ".pdf":
                if not PDF2IMG_OK:
                    return None
                pgs = convert_from_path(src, first_page=item.get("pag", 0) + 1, last_page=item.get("pag", 0) + 1,
                                        dpi=dpi, poppler_path=(POPPLER_CAMINHO or None))
                img = pgs[0] if pgs else None
            else:
                img = Image.open(src)
                img.load()
            if img is None:
                return None
            if item.get("rot"):
                img = img.rotate(-item["rot"], expand=True)
            img.thumbnail(caixa)
            return ImageTk.PhotoImage(img)
        except Exception:
            return None

    def _ampliar(self, item: dict, pai):
        """Clique na miniatura: mostra o arquivo grande (ajustado à tela). Esc / clique fecham."""
        caixa = (int(self.root.winfo_screenwidth() * 0.8), int(self.root.winfo_screenheight() * 0.85))
        foto = self._miniatura(item, caixa=caixa, dpi=150)
        if foto is None:
            self._abrir_arquivo(item["src"])
            return
        z = tk.Toplevel(pai)
        z.title(os.path.basename(item["src"]) + "  —  clique ou Esc para fechar")
        z.configure(bg="black")
        z.transient(pai)
        z._foto = foto
        lbl = tk.Label(z, image=foto, bg="black", cursor="hand2")
        lbl.pack()
        for w in (z, lbl):
            w.bind("<Button-1>", lambda e: z.destroy())
        z.bind("<Escape>", lambda e: z.destroy())
        z.update_idletasks()
        z.geometry("+%d+%d" % (max(0, (z.winfo_screenwidth() - z.winfo_reqwidth()) // 2),
                               max(0, (z.winfo_screenheight() - z.winfo_reqheight()) // 2 - 20)))
        z.grab_set()
        z.focus_force()

    def _dialogo_resumo_envio(self, feitos: list, erros: list, diario):
        """Resultado do envio, com a opção de DESFAZER tudo (devolve nomes, apaga cópias da rede, tira de PROCESSADOS)."""
        win = tk.Toplevel(self.root)
        win.title("Envio concluído")
        win.configure(bg=BG)
        win.transient(self.root)
        tk.Label(win, text=f"🎉  {len(feitos)} arquivo(s) enviado(s)" + (f"   ·   ⚠ {len(erros)} com problema" if erros else "")
                 + (f"   ·   ⏭ {self.pulados} pulado(s)" if self.pulados else ""),
                 font=("Segoe UI", 12, "bold"), bg=BG, fg=GRN if not erros else YEL).pack(anchor="w", padx=16, pady=(14, 6))
        linhas = [f"✓ {os.path.basename(a)}  →  {b}" for a, b in feitos[:14]]
        if len(feitos) > 14:
            linhas.append(f"… (+{len(feitos) - 14})")
        linhas += [f"❌ {a}: {b}" for a, b in erros]
        tk.Label(win, text="\n".join(linhas), font=("Consolas", 9), bg=PANEL, fg=FG, justify="left", anchor="w",
                 padx=10, pady=8, wraplength=esc(700)).pack(fill="x", padx=16)
        rod = tk.Frame(win, bg=BG)
        rod.pack(fill="x", padx=16, pady=14)
        Botao(rod, text="OK", font=("Segoe UI", 11, "bold"), bg=DARK_GRN, fg=FG, relief="flat", padx=24, pady=6,
                  cursor="hand2", command=win.destroy).pack(side="right")

        def desfazer_tudo():
            if not messagebox.askyesno("Desfazer o envio",
                    "Desfazer TODO este envio?\n\nOs arquivos voltam aos nomes e pastas originais e as cópias na rede são removidas.",
                    parent=win):
                return
            res = diario.desfazer()
            messagebox.showinfo("Desfazer", res or "Envio desfeito.", parent=win)
            win.destroy()
        if diario is not None:
            Botao(rod, text="↩  Desfazer este envio", font=("Segoe UI", 10), bg=PERIGO_BG, fg=FG, relief="flat",
                      padx=14, pady=6, cursor="hand2", command=desfazer_tudo).pack(side="left")
        win.bind("<Return>", lambda e: win.destroy())
        win.grab_set()
        win.wait_window()

    # ══════════════════════════════════════════════════════════════════════════
    # Tipos de documento
    # ══════════════════════════════════════════════════════════════════════════

    def _rebuild_tipos(self):
        for w in self.frame_tipos.winfo_children():
            w.destroy()
        for t in DOC_TYPES:
            row = tk.Frame(self.frame_tipos, bg=BG)
            row.pack(fill="x")
            Opcao(row, text=t, variable=self.var_tipo,
                           value=t, font=("Segoe UI", 11),
                           bg=BG, fg=FG, selectcolor=CARD,
                           activebackground=BG, activeforeground=FG,
                           pady=4, cursor="hand2", takefocus=0
                           ).pack(side="left", anchor="w")
            row.bind("<Button-1>", lambda e: self.frame_tipos.focus_set())
        if DOC_TYPES and self.var_tipo.get() not in DOC_TYPES:
            self.var_tipo.set(DOC_TYPES[0])

    def _personalizar_tipos(self):
        """Tipos de documento (o sufixo do nome do arquivo) e a REGRA de cada um (opcional)."""
        win = tk.Toplevel(self.root)
        win.title("Tipos de documento e regras")
        win.geometry(_tema.tam_janela(win, 760, 560))
        win.minsize(*_tema.caber(win, 620, 420))
        win.configure(bg=BG)
        win.transient(self.root)

        tk.Label(win, text="Tipos de documento (sufixos) e regras", font=("Segoe UI", 13, "bold"), bg=BG, fg=FG
                 ).pack(anchor="w", padx=18, pady=(14, 2))
        tk.Label(win, text="Cada linha é um sufixo do nome do arquivo (ex.: ATESTADO). Em “Regra” (opcional) diga o que procurar no texto do "
                           "documento para o programa escolher esse tipo sozinho — você continua podendo trocar à mão.\n"
                           "Escreva palavras e combine com OR (ou), AND (e), NOT (não) e parênteses. Palavras seguidas são uma frase. "
                           "Não importam acentos nem maiúsculas.\n"
                           "Exemplos:   atestado or medico      ·      declaracao and (comparecimento or acompanhante)      ·      laudo and not odontologico",
                 font=("Segoe UI", 9), bg=BG, fg=FG2, wraplength=esc(700), justify="left").pack(anchor="w", padx=18, pady=(0, 8))

        rod = tk.Frame(win, bg=BG)
        rod.pack(side="bottom", fill="x", padx=18, pady=(6, 14))
        msg = tk.StringVar(value="")
        tk.Label(win, textvariable=msg, font=("Segoe UI", 9), bg=BG, fg=YEL, anchor="w").pack(side="bottom", fill="x", padx=18)

        cab = tk.Frame(win, bg=BG)
        cab.pack(fill="x", padx=18)
        tk.Label(cab, text="Sufixo (tipo)", font=("Segoe UI", 9, "bold"), bg=BG, fg=FG2, width=28, anchor="w").pack(side="left")
        tk.Label(cab, text="Regra (opcional)", font=("Segoe UI", 9, "bold"), bg=BG, fg=FG2, anchor="w").pack(side="left", padx=(8, 0))

        miolo = tk.Frame(win, bg=BG)
        miolo.pack(fill="both", expand=True, padx=18, pady=(2, 4))
        cv = tk.Canvas(miolo, bg=BG, highlightthickness=0)
        sb = ttk.Scrollbar(miolo, orient="vertical", command=cv.yview)
        cv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        cv.pack(side="left", fill="both", expand=True)
        lista = tk.Frame(cv, bg=BG)
        jan = cv.create_window((0, 0), window=lista, anchor="nw")
        lista.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.bind("<Configure>", lambda e: cv.itemconfigure(jan, width=e.width))
        lista.columnconfigure(1, weight=1)
        linhas = []                                 # [(v_tipo, v_regra, widgets, v_status)]
        contador = [0]

        def nova_linha(tipo="", regra=""):
            r = contador[0]
            contador[0] += 1
            vt, vr, vs = tk.StringVar(value=tipo), tk.StringVar(value=regra), tk.StringVar(value="")
            e1 = Campo(lista, textvariable=vt, width=28)
            e1.grid(row=r * 2, column=0, sticky="w", pady=(6, 0))
            e2 = Campo(lista, textvariable=vr)
            e2.grid(row=r * 2, column=1, sticky="ew", padx=(8, 6), pady=(6, 0))
            ls = tk.Label(lista, textvariable=vs, font=("Segoe UI", 8), bg=BG, fg=FG2, anchor="w")
            ls.grid(row=r * 2 + 1, column=1, sticky="w", padx=(8, 0))
            item = [vt, vr, [e1, e2, ls], vs]

            def apagar():
                for w in item[2] + [bx]:
                    w.destroy()
                linhas.remove(item)
            bx = Botao(lista, text="✖", width=3, command=apagar)
            bx.grid(row=r * 2, column=2, pady=(6, 0))

            def checar(*_):
                erro = AN.validar_regra(vr.get())
                if erro:
                    vs.set("⚠ " + erro)
                    ls.config(fg=YEL)
                elif vr.get().strip():
                    vs.set("✔ regra válida")
                    ls.config(fg=GRN)
                else:
                    vs.set("sem regra: escolha o tipo à mão")
                    ls.config(fg=FG2)
            vr.trace_add("write", checar)
            checar()
            linhas.append(item)
            return e1

        for t_ in DOC_TYPES:
            nova_linha(t_, DOC_REGRAS.get(t_, ""))

        def mais():
            e = nova_linha()
            e.focus_set()
            cv.update_idletasks()
            cv.yview_moveto(1.0)

        def testar():
            texto = getattr(self, "_texto_ocr_atual", "")
            if not texto.strip():
                messagebox.showinfo("Testar regras", "Abra um documento na tela de conferência primeiro: o teste usa o texto lido dele.", parent=win)
                return
            res = []
            for vt, vr, _w, _vs in linhas:
                tipo = vt.get().strip().upper()
                if tipo and vr.get().strip():
                    ok, termos = AN.avaliar_regra(vr.get(), texto)
                    res.append(("✅ " if ok else "⬜ ") + tipo + (f"   (achou: {', '.join(x.lower() for x in termos)})" if ok else ""))
            messagebox.showinfo("Testar regras", "Com o texto do documento aberto:\n\n" + ("\n".join(res) if res else "(nenhuma regra cadastrada)"), parent=win)

        def salvar():
            novos, regras = [], {}
            for vt, vr, _w, _vs in linhas:
                tipo = vt.get().strip().upper()
                if not tipo or tipo in novos:
                    continue
                erro = AN.validar_regra(vr.get())
                if erro:
                    msg.set(f"⚠ Regra de {tipo}: {erro}")
                    return
                novos.append(tipo)
                if vr.get().strip():
                    regras[tipo] = vr.get().strip()
            if not novos:
                msg.set("⚠ Cadastre pelo menos um tipo.")
                return
            DOC_TYPES.clear()
            DOC_TYPES.extend(novos)
            DOC_REGRAS.clear()
            DOC_REGRAS.update(regras)
            try:
                self._rebuild_tipos()
            except Exception:
                pass
            self._save_json()
            self._atualizar_tipos_txt()
            if getattr(self, "_texto_ocr_atual", ""):
                self._aplicar_tipo_por_regra(self._texto_ocr_atual)
            win.destroy()

        Botao(rod, text="＋  Adicionar tipo", command=mais).pack(side="left")
        Botao(rod, text="🧪  Testar com o documento aberto", command=testar).pack(side="left", padx=(8, 0))
        Botao(rod, text="💾  Salvar", command=salvar, bg=DARK_GRN).pack(side="right")
        Botao(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=(0, 8))
        win.update_idletasks()
        try:
            win.geometry("+%d+%d" % (self.root.winfo_rootx() + 50, self.root.winfo_rooty() + 40))
        except Exception:
            pass
        win.grab_set()

    # ══════════════════════════════════════════════════════════════════════════
    # Helpers de UI
    # ══════════════════════════════════════════════════════════════════════════

    # ── todos os nomes achados no documento, do mais provável ao menos provável ──
    def _nomes_achados(self, texto: str) -> list:
        """[(nome, pontuação, origem)] em ordem decrescente. origem: 'planilha' | 'rótulo' | 'comum' | 'parecido'."""
        achados = {}

        def add(nome, pont, origem):
            k = _normalizar(nome).strip()
            if len(k) < 3:
                return
            if k not in achados or achados[k][1] < pont:
                achados[k] = [nome if origem == "planilha" else k, pont, origem]

        if not (texto or "").strip():
            return []
        tn = re.sub(r"\s+", " ", _normalizar(texto)).strip()
        for n in AN.candidatos_rotulados(texto, ROTULOS_NOME, FRASES_NOME):
            add(n, 3.0 + AN.pontuar_nome(n), "rótulo")
        if self.var_nomes_comuns.get():
            for n, p in AN.candidatos_comuns(texto):
                add(n, p, "comum")
        if self._nomes_norm_map:
            for k, orig in self._nomes_norm_map.items():                 # nomes da planilha que aparecem no texto
                if len(k) >= 6 and k in tn:
                    add(orig, 8.0 + len(k) / 10.0, "planilha")
            for k, (nome, pont, origem) in list(achados.items()):         # candidatos que batem com alguém da planilha
                if origem != "planilha":
                    m = _match_por_tokens(k, self._nomes_norm_map)
                    if m:
                        add(m, pont + 5.0, "planilha")
            for s in getattr(self, "_sugestoes_ocr", []):
                add(s, 4.0, "parecido")
        # a planilha já cobre o candidato lido: não repete o mesmo nome em duas linhas
        lista = sorted(achados.values(), key=lambda x: -x[1])
        return [(n, p, o) for n, p, o in lista[:8]]

    def _atualizar_achados(self, escolhido: str):
        """Mostra (ou esconde) a lista de nomes achados. Clique em um nome para usá-lo."""
        bloco = getattr(self, "bloco_achados", None)
        if bloco is None:
            return
        try:
            for w in bloco.winfo_children():
                w.destroy()
            lista = list(getattr(self, "_achados_ocr", []))
            esc_k = _normalizar(escolhido or "").strip()
            if esc_k and all(_normalizar(n).strip() != esc_k for n, _p, _o in lista):
                lista.insert(0, (escolhido, 99.0, "escolhido"))
            if len(lista) < 2:
                bloco.pack_forget()
                return
            tk.Label(bloco, text="NOMES ACHADOS NO DOCUMENTO  (do mais ao menos provável — clique para usar)",
                     font=("Segoe UI", 8, "bold"), bg=BG, fg=FG2, anchor="w", wraplength=esc(330), justify="left"
                     ).pack(fill="x", padx=12, pady=(6, 2))
            etiqueta = {"planilha": "📋 planilha", "rótulo": "🏷 rótulo", "comum": "👤 nome comum", "parecido": "≈ parecido", "escolhido": "✎ atual"}
            for i, (nome, _p, origem) in enumerate(lista, 1):
                atual = bool(esc_k) and _normalizar(nome).strip() == esc_k
                linha = tk.Label(bloco, text=f"{i}.  {nome}   ·  {etiqueta.get(origem, origem)}" + ("   ✔" if atual else ""),
                                 font=("Segoe UI", 9, "bold" if atual else "normal"), bg=PANEL if atual else BG, fg=FG,
                                 anchor="w", justify="left", cursor="hand2", padx=8, pady=3, wraplength=esc(320))
                linha.pack(fill="x", padx=12, pady=1)
                linha.bind("<Button-1>", lambda e, n=nome: self._usar_nome_achado(n))
                if not atual:
                    linha.bind("<Enter>", lambda e, w=linha: w.config(bg=CARD))
                    linha.bind("<Leave>", lambda e, w=linha: w.config(bg=BG))
            if not bloco.winfo_ismapped():
                bloco.pack(fill="x", after=self.frm_nome)
        except tk.TclError:
            pass

    def _usar_nome_achado(self, nome: str):
        self._nome_editado = True
        self.var_nome.set(nome)
        self.var_re.set("")
        self._autofill_re_para_nome(nome)
        self._hide_sug()
        self._atualizar_achados(nome)
        try:
            self.entry_nome.focus_set()
            self.entry_nome.icursor(tk.END)
        except tk.TclError:
            pass

    def _ao_mudar_tipo(self, *_):
        """Mudou o tipo: se foi a pessoa (e não a regra), a regra deixa de trocar neste documento."""
        if not self._aplicando_tipo:
            self._tipo_manual = True

    def _aplicar_tipo_por_regra(self, texto: str):
        """Escolhe o tipo (sufixo) pelas regras cadastradas — a pessoa ainda pode trocar à mão."""
        self._texto_ocr_atual = texto or ""
        lbl = getattr(self, "lbl_tipo_auto", None)
        if lbl is None:
            return
        try:
            if not (texto or "").strip():
                lbl.config(text="")
                return
            tipo, termos = AN.tipo_por_regras(DOC_TYPES, DOC_REGRAS, texto)
            if not tipo:
                lbl.config(text="")
                return
            achou = ", ".join(x.lower() for x in termos[:3])
            if self._tipo_manual and self.var_tipo.get() != tipo:
                lbl.config(text=f"✨ A regra sugere {tipo} (achou: {achou}), mas você escolheu outro.", fg=FG2)
                return
            self._aplicando_tipo = True
            try:
                self.var_tipo.set(tipo)
            finally:
                self._aplicando_tipo = False
            lbl.config(text=f"✨ Tipo escolhido pela regra: {tipo}  (achou: {achou})", fg=GRN)
        except Exception:
            pass

    def _preview(self, *_):
        nome = self.var_nome.get().strip().upper()
        tipo = self.var_tipo.get()
        re_val = self.var_re.get().strip()
        if self.files and self.idx < len(self.files):
            ext = Path(self.files[self.idx]).suffix
            if nome and tipo:
                base = self._montar_base_nome(re_val, nome, tipo)
                aviso = ""
                if self.var_usar_data.get():
                    try:
                        if not _normalizar_data(self.var_data.get()):
                            aviso = "\n⚠ falta a data"
                    except ValueError:
                        aviso = "\n⚠ data inválida"
                self.lbl_saida.config(text=f"💾  {base}{ext}{aviso}", fg=YEL if aviso else GRN)
            else:
                faltando = []
                if not nome: faltando.append("nome")
                if not tipo: faltando.append("tipo")
                self.lbl_saida.config(text=f"(falta: {', '.join(faltando)})", fg=FG2)

    def _update_prog(self):
        total = len(self.files)
        self.lbl_prog.config(
            text=f"Arquivo  {min(self.idx + 1, total)} / {total}" if total else "Nenhum arquivo")
        try:
            self.prog_bar.config(maximum=max(1, total), value=min(self.idx, total))
        except Exception:
            pass

    def _update_stats(self):
        self.lbl_stats.config(
            text=f"✅ Prontos p/ enviar: {self.renomeados}    ⏭ Pulados: {self.pulados}")


# ── Entry point ───────────────────────────────────────────────────────────────

def _check_deps():
    msgs = []
    if not PIL_OK:         msgs.append("  pip install Pillow")
    if not PANDAS_OK:      msgs.append("  pip install pandas openpyxl")
    if not PDF2IMG_OK:     msgs.append("  pip install pdf2image  (+poppler)")
    if not PYTESSERACT_OK: msgs.append("  pip install pytesseract")
    if not TESSERACT_OK:   msgs.append("  Instale o Tesseract (o PROGRAMA, não só o pacote python):\n"
                                        "    Windows: https://github.com/UB-Mannheim/tesseract/wiki\n"
                                        "    Linux:   sudo apt install tesseract-ocr tesseract-ocr-por\n"
                                        "    Mac:     brew install tesseract tesseract-lang")
    if not PDFPLUMBER_OK:  msgs.append("  pip install pdfplumber")
    if not PYPDF_OK:       msgs.append("  pip install pypdf   (necessário só para GIRAR arquivos PDF)")
    if msgs:
        print("Dependências opcionais faltando:")
        print("\n".join(msgs))
        print()

if __name__ == "__main__":
    _check_deps()
    _tema.definir_app_id("CentralPDF.RenomearDocs")      # zoom do Windows + ícone próprio na barra de tarefas
    root = tk.Tk()
    _tema.aplicar_tema(root)
    _estilos_extras()
    App(root)
    root.mainloop()