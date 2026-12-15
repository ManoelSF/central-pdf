# -*- coding: utf-8 -*-
"""
cpdf_caminhos.py — UM arquivo de caminhos para todos os programas.

Guarda, num único JSON, os caminhos que os programas repetiam cada um no seu .json:
planilha de funcionários, Tesseract, Poppler, pastas de prontuários (ativos/desligados), raiz das rescisões,
pasta de saída padrão e a pasta de onde vêm as atualizações.

Onde fica o arquivo:
  • ambiente de desenvolvimento (este módulo está numa pasta "_comum"):  <pasta de programas>\\caminhos.json
  • pacote instalado em outro computador:                               %APPDATA%\\CentralPDF\\caminhos.json
  • para testes/ajustes, a variável de ambiente CPDF_CAMINHOS aponta para outro arquivo.

Uso nos programas:
    import cpdf_caminhos as caminhos
    caminhos.vincular(var_tk, "planilha_funcionarios")   # a variável passa a ler/gravar o caminho global
    caminhos.get("tesseract")                            # lê
    caminhos.dialogo(janela)                             # janela para editar todos
Só caminhos que EXISTEM são gravados (evita guardar "C:\\Us" enquanto a pessoa digita).
"""
import json
import shutil
import os
import threading
import tempfile

def esc(px):
    """Tamanho em pixels ajustado ao zoom do Windows (só os programas com tema_central tratam; nos outros fica como está).
    A importação é feita na hora do uso para não criar importação circular com o tema_central."""
    try:
        from tema_central import esc as _esc
        return _esc(px)
    except Exception:
        return int(px)

def caminho_seguro(p):
    """Caminho que programas externos antigos (o Tesseract 5) conseguem abrir mesmo com acento no nome da pasta ('C:\\Users\\João\\...').
    O Tesseract quebra com 'filesystem error: Cannot convert character sequence' quando o caminho do .exe tem letra acentuada;
    a forma curta do Windows (8.3, 'C:\\Users\\JOAO~1\\...') não tem esse problema. Sem acento (ou fora do Windows) devolve o mesmo caminho."""
    try:
        if not p or os.name != "nt" or p.isascii() or not os.path.exists(p):
            return p
        import ctypes
        buf = ctypes.create_unicode_buffer(2048)
        n = ctypes.windll.kernel32.GetShortPathNameW(os.path.abspath(p), buf, 2048)
        return buf.value if 0 < n < 2048 and buf.value.isascii() else p
    except Exception:
        return p


# chave → (rótulo, tipo)   tipo: "arquivo" | "pasta"
CHAVES = {
    "planilha_funcionarios": ("Cadastro (planilha de pessoas)", "arquivo"),
    "tesseract": ("Executável do Tesseract (OCR)", "arquivo"),
    "poppler": ("Pasta bin do Poppler", "pasta"),
    "pasta_atualizacao": ("Pasta com os pacotes de atualização (opcional; por padrão vem do GitHub)", "pasta"),
}

_LOCK = threading.RLock()
_cache = {"dados": None, "arquivo": None, "mtime": None}


def arquivo_caminhos() -> str:
    env = os.environ.get("CPDF_CAMINHOS")
    if env:
        return env
    pasta = os.path.dirname(os.path.abspath(__file__))
    if os.path.basename(pasta).lower() == "_comum":
        return os.path.join(os.path.dirname(pasta), "caminhos.json")
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    novo = os.path.join(base, "CentralPDF", "caminhos.json")
    if not os.path.exists(novo):
        antigo = _caminhos_de_versao_anterior(base, novo)
        if antigo:
            try:
                os.makedirs(os.path.dirname(novo), exist_ok=True)
                shutil.copy2(antigo, novo)
            except OSError:
                return antigo
    return novo


_procurou_anterior = {"feito": False, "achado": ""}


def _caminhos_de_versao_anterior(base: str, novo: str) -> str:
    """Versões anteriores gravavam o caminhos.json em outra pasta de %APPDATA%. Acha esse arquivo (uma vez por execução)
    para ninguém perder o que já configurou."""
    if _procurou_anterior["feito"]:
        return _procurou_anterior["achado"]
    _procurou_anterior["feito"] = True
    try:
        for nome in os.listdir(base):
            cand = os.path.join(base, nome, "caminhos.json")
            if os.path.abspath(cand) == os.path.abspath(novo) or not os.path.isfile(cand):
                continue
            with open(cand, "r", encoding="utf-8-sig") as f:
                dados = json.load(f)
            if isinstance(dados, dict) and any(k in CHAVES for k in dados):
                _procurou_anterior["achado"] = cand
                break
    except Exception:
        pass
    return _procurou_anterior["achado"]


def _existe(chave, valor) -> bool:
    tipo = CHAVES.get(chave, ("", "arquivo"))[1]
    return os.path.isdir(valor) if tipo == "pasta" else os.path.isfile(valor)


def carregar() -> dict:
    """Lê o arquivo (com cache; relê se foi alterado por outro programa)."""
    with _LOCK:
        arq = arquivo_caminhos()
        try:
            mt = os.path.getmtime(arq)
        except OSError:
            mt = None
        if _cache["dados"] is None or _cache["arquivo"] != arq or _cache["mtime"] != mt:
            dados = {}
            if mt is not None:
                try:
                    with open(arq, "r", encoding="utf-8-sig") as f:
                        lido = json.load(f)
                    if isinstance(lido, dict):
                        dados = lido
                except Exception:
                    dados = {}
            _cache.update(dados=dados, arquivo=arq, mtime=mt)
        return dict(_cache["dados"])


def salvar(dados: dict) -> bool:
    with _LOCK:
        arq = arquivo_caminhos()
        try:
            os.makedirs(os.path.dirname(os.path.abspath(arq)), exist_ok=True)
            fd, tmp = tempfile.mkstemp(prefix=".caminhos_", suffix=".tmp", dir=os.path.dirname(os.path.abspath(arq)))
            with os.fdopen(fd, "w", encoding="utf-8") as f:
                json.dump(dados, f, indent=4, ensure_ascii=False)
            os.replace(tmp, arq)
            _cache.update(dados=dict(dados), arquivo=arq, mtime=os.path.getmtime(arq))
            return True
        except Exception:
            return False


def get(chave: str, padrao: str = "") -> str:
    v = carregar().get(chave, "")
    return v if isinstance(v, str) and v.strip() else padrao


def set(chave: str, valor: str, so_se_existir: bool = True) -> bool:  # noqa: A001 (nome curto de propósito)
    valor = (valor or "").strip()
    with _LOCK:
        dados = carregar()
        if dados.get(chave, "") == valor:
            return True
        if valor and so_se_existir and not _existe(chave, valor):
            return False
        dados[chave] = valor
        return salvar(dados)


# ── CADASTRO: a planilha de pessoas, no formato que a pessoa escolher ──────────────────────────────────────────────
# O programa NÃO exige colunas com nome fixo: em "⚙ Formato do cadastro" a pessoa diz qual coluna é o código (RE, CPF,
# nº do processo…), qual é o nome e, se quiser, qual indica quem saiu/ficou inativo; também a linha do cabeçalho, a aba
# (Excel) e o separador (CSV). Isso vira o "perfil" (chave "cadastro" do caminhos.json). Sem perfil, vale a detecção
# automática pelo cabeçalho, como sempre foi.
PERFIL_PADRAO = {"arquivo": "", "cabecalho": 1, "aba": "", "separador": "", "codificacao": "",
                 "colunas": {}, "rotulo_codigo": "Código", "valor_saiu": ""}
PAPEIS_COLUNA = ("re", "nome", "cargo", "admissao", "saida")        # "re" = o código que identifica a pessoa
SEM_COLUNA = "-"                                                    # valor que desliga uma coluna opcional


def perfil_cadastro() -> dict:
    d = carregar().get("cadastro")
    p = dict(PERFIL_PADRAO)
    if isinstance(d, dict):
        p.update(d)
    p["colunas"] = dict(p.get("colunas") or {})
    return p


def salvar_perfil_cadastro(perfil: dict) -> bool:
    dados = carregar()
    dados["cadastro"] = perfil
    return salvar(dados)


def rotulo_codigo() -> str:
    """Como o código da pessoa é chamado nas telas (ex.: RE, CPF, Código)."""
    return (perfil_cadastro().get("rotulo_codigo") or "Código").strip() or "Código"


def _mesmo_arquivo(a: str, b: str) -> bool:
    try:
        return bool(a) and bool(b) and os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))
    except Exception:
        return False


def _perfil_do(caminho: str):
    p = perfil_cadastro()
    return p if _mesmo_arquivo(p.get("arquivo", ""), caminho) else None


# Base de exemplo: "Funcionário;Nome Funcionário;Cargo;Data Admissão;Data Saida" (separador ';' e cp1252). Quem tem
# "Data Saida" preenchida é considerado desligado/inativo; vazia = ativo.
def _norm(t) -> str:
    import re as _re
    import unicodedata
    t = unicodedata.normalize("NFD", str(t))
    t = "".join(c for c in t if unicodedata.category(c) != "Mn").upper()
    return _re.sub(r"\s+", " ", _re.sub(r"[^A-Z0-9 ]", " ", t)).strip()


def abas_do_excel(caminho: str) -> list:
    try:
        import openpyxl
        wb = openpyxl.load_workbook(caminho, read_only=True)
        nomes = list(wb.sheetnames)
        wb.close()
        return nomes
    except Exception:
        return []


def ler_tabela(caminho: str, perfil=None, **kw):
    """DataFrame (tudo texto) de .xlsx/.xls/.csv. Usa o perfil do cadastro (cabeçalho, aba, separador, codificação) se este
    arquivo for o do cadastro; senão: CSV com separador detectado (';' , ','), utf-8 ou cp1252, cabeçalho na 1ª linha."""
    import pandas as pd
    p = perfil if perfil is not None else _perfil_do(caminho)
    cab = max(0, int((p or {}).get("cabecalho", 1) or 1) - 1)
    if str(caminho).lower().endswith((".csv", ".txt")):
        sep = (p or {}).get("separador") or None
        encs = [(p or {}).get("codificacao")] if (p or {}).get("codificacao") else ["utf-8-sig", "cp1252"]
        erro = None
        for enc in encs:
            try:
                df = pd.read_csv(caminho, sep=sep, engine="python", encoding=enc, dtype=str, header=cab, **kw)
                return df.dropna(how="all")
            except UnicodeDecodeError as e:
                erro = e
        raise erro
    aba = (p or {}).get("aba") or 0
    try:
        return pd.read_excel(caminho, dtype=str, header=cab, sheet_name=aba, **kw)
    except ValueError as e:
        if aba != 0 and "Worksheet" in str(e):
            raise ValueError(f"Não achei a aba “{aba}” nessa planilha. Confira em ⚙ Formato do cadastro.")
        raise


def _detectar_colunas(df) -> dict:
    cols = {c: _norm(c) for c in df.columns}
    ach = {}
    ach["nome"] = next((c for c, n in cols.items() if "NOME" in n), None) \
        or next((c for c, n in cols.items() if "COLABORADOR" in n or "FUNCIONARIO" in n or "CLIENTE" in n), None)
    ach["re"] = next((c for c, n in cols.items() if c != ach["nome"] and any(p in n.split() or n == p for p in ("RE", "REGISTRO", "MATRICULA", "CPF", "CODIGO", "PROCESSO", "DOCUMENTO", "INSCRICAO", "ID"))), None) \
        or next((c for c, n in cols.items() if c != ach["nome"] and any(p in n for p in ("REGISTRO", "MATRICULA"))), None) \
        or next((c for c, n in cols.items() if c != ach["nome"] and n in ("FUNCIONARIO", "COD", "CODIGO FUNCIONARIO", "COD FUNCIONARIO")), None)
    ach["cargo"] = next((c for c, n in cols.items() if "CARGO" in n.split()), None)
    ach["admissao"] = next((c for c, n in cols.items() if ("ADMISSAO" in n or n == "ENTRADA") and "DEMISSAO" not in n), None)
    ach["saida"] = next((c for c, n in cols.items() if any(p in n for p in ("SAIDA", "DEMISSAO", "DESLIGAMENTO"))), None)
    return {k: v for k, v in ach.items() if v is not None}


def colunas_base(df, caminho=None, perfil=None) -> dict:
    """Colunas da base: {'re' (código), 'nome', 'cargo', 'admissao', 'saida'} (as que existirem). O que a pessoa escolheu em
    ⚙ Formato do cadastro tem prioridade; o resto é achado pelo cabeçalho."""
    ach = _detectar_colunas(df)
    p = perfil if perfil is not None else (_perfil_do(caminho) if caminho else None)
    if p and p.get("colunas"):
        por_norma = {_norm(c): c for c in df.columns}
        for papel, nome_col in p["colunas"].items():
            if papel not in PAPEIS_COLUNA:
                continue
            if nome_col == SEM_COLUNA:
                ach.pop(papel, None)
            elif nome_col and (nome_col in df.columns or _norm(nome_col) in por_norma):
                ach[papel] = nome_col if nome_col in df.columns else por_norma[_norm(nome_col)]
    return ach


def _vazio(v) -> bool:
    return str(v).strip().lower() in ("", "nan", "nat", "none")


def _saiu(valor, perfil) -> bool:
    """A pessoa saiu/está inativa? Com 'valor_saiu' preenchido, só esse texto conta; senão, qualquer valor preenchido."""
    alvo = ((perfil or {}).get("valor_saiu") or "").strip()
    if alvo:
        return _norm(valor) == _norm(alvo)
    return not _vazio(valor)


def carregar_cadastro(caminho: str) -> list:
    """Lista de pessoas: [{'codigo','nome','cargo','admissao','saida','ativo','extras':{coluna: valor}}]."""
    p = _perfil_do(caminho)
    return carregar_cadastro_de(ler_tabela(caminho, perfil=p), p)


def carregar_cadastro_de(df, p=None) -> list:
    """Igual a carregar_cadastro, mas a partir de uma tabela já lida e de um perfil (usado na prévia da janela)."""
    import re as _re
    if df.empty or len(df.columns) == 0:
        raise ValueError("A planilha está vazia.")
    c = colunas_base(df, perfil=p)
    if "re" not in c or "nome" not in c:
        raise ValueError("Não achei as colunas de código e de nome. Abra “⚙ Formato do cadastro” e indique quais colunas usar. "
                         "Colunas lidas: " + ", ".join(str(x) for x in df.columns))
    pessoas = []
    for _, row in df.iterrows():
        cod = str(row[c["re"]]).strip()
        nome = str(row[c["nome"]]).strip()
        if _vazio(cod) or _vazio(nome):
            continue
        if cod.endswith(".0"):
            cod = cod[:-2]
        item = {"codigo": cod, "nome": _re.sub(r"\s+", " ", nome),
                "extras": {str(k): ("" if _vazio(v) else str(v).strip()) for k, v in row.items()}}
        for papel in ("cargo", "admissao", "saida"):
            item[papel] = "" if papel not in c or _vazio(row[c[papel]]) else str(row[c[papel]]).strip()
        item["ativo"] = not (("saida" in c) and _saiu(row[c["saida"]], p))
        pessoas.append(item)
    return pessoas


def carregar_re_nome(caminho: str, somente=None) -> dict:
    """{código: NOME} da base (.xlsx ou .csv). somente='ativos' | 'desligados' filtra pela coluna de situação (se existir)."""
    base = {}
    for pessoa in carregar_cadastro(caminho):
        if somente == "ativos" and not pessoa["ativo"]:
            continue
        if somente == "desligados" and pessoa["ativo"]:
            continue
        base[pessoa["codigo"]] = pessoa["nome"]
    return base


def criar_cadastro_vazio(caminho: str, colunas: list, coluna_codigo: int = 0, coluna_nome: int = 1) -> dict:
    """Cria a planilha (.xlsx) só com o cabeçalho escolhido e já registra o formato (perfil). Devolve o perfil."""
    import openpyxl
    colunas = [str(c).strip() for c in colunas if str(c).strip()]
    if len(colunas) < 2:
        raise ValueError("Informe pelo menos duas colunas (código e nome).")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cadastro"
    ws.append(colunas)
    for i, nome in enumerate(colunas, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = max(14, min(46, len(nome) + 10))
    os.makedirs(os.path.dirname(os.path.abspath(caminho)), exist_ok=True)
    wb.save(caminho)
    wb.close()
    p = perfil_cadastro()
    p.update({"arquivo": caminho, "cabecalho": 1, "aba": "", "separador": "", "codificacao": "",
              "colunas": {"re": colunas[coluna_codigo], "nome": colunas[coluna_nome]}, "rotulo_codigo": colunas[coluna_codigo]})
    salvar_perfil_cadastro(p)
    return p


def adicionar_pessoa(caminho: str, codigo: str, nome: str, extras: dict = None):
    """Acrescenta uma pessoa ao fim da planilha, na coluna certa de cada informação (extras: {nome da coluna: valor}).
    Funciona com .xlsx (mantém formatação e outras abas) e .csv. Levanta ValueError se faltar coluna."""
    p = _perfil_do(caminho)
    df = ler_tabela(caminho, perfil=p)
    c = colunas_base(df, perfil=p)
    if "re" not in c or "nome" not in c:
        raise ValueError("Não achei as colunas de código e de nome para gravar. Abra “⚙ Formato do cadastro”.")
    valores = {str(c["re"]): codigo, str(c["nome"]): nome}
    valores.update({str(k): v for k, v in (extras or {}).items() if k in [str(x) for x in df.columns]})
    cab = list(map(str, df.columns))
    if str(caminho).lower().endswith((".csv", ".txt")):
        import csv
        enc = (p or {}).get("codificacao") or "utf-8-sig"
        for e in ([enc] if (p or {}).get("codificacao") else ["utf-8-sig", "cp1252"]):
            try:
                with open(caminho, encoding=e, newline="") as fh:
                    amostra = fh.read(4096)
                enc = e
                break
            except UnicodeDecodeError:
                continue
        sep = (p or {}).get("separador") or (";" if amostra.count(";") >= amostra.count(",") else ",")
        with open(caminho, "a", encoding=enc, newline="") as fh:
            if not amostra.endswith(("\n", "\r")):
                fh.write("\r\n")
            csv.writer(fh, delimiter=sep).writerow([valores.get(h, "") for h in cab])
        return
    import openpyxl
    wb = openpyxl.load_workbook(caminho)
    ws = wb[(p or {}).get("aba")] if (p or {}).get("aba") in wb.sheetnames else wb.worksheets[0]
    linha_cab = int((p or {}).get("cabecalho", 1) or 1)
    nomes = {str(cel.value).strip(): cel.column for cel in ws[linha_cab] if cel.value is not None}
    prox = ws.max_row + 1
    for h, v in valores.items():
        col = nomes.get(h.strip())
        if col:
            ws.cell(row=prox, column=col, value=v)
    wb.save(caminho)
    wb.close()



def vincular(var, chave: str):
    """Liga uma tk.StringVar a um caminho global.
    • se o global já tem valor → a variável passa a ter esse valor (fonte única);
    • se o global está vazio e a variável tem um caminho válido → ele vira o global (migração);
    • daí em diante, mudanças VÁLIDAS na variável atualizam o global."""
    try:
        atual = (var.get() or "").strip()
    except Exception:
        return
    glob = get(chave)
    if glob and not _existe(chave, glob):      # caminho global que não existe mais (pasta apagada, outro PC): ignora
        glob = ""
    if glob:
        if atual != glob:
            var.set(glob)
    elif atual:
        set(chave, atual)

    def _mudou(*_):
        try:
            v = (var.get() or "").strip()
        except Exception:
            return
        if v and v != get(chave):
            set(chave, v)
    try:
        var.trace_add("write", _mudou)
    except Exception:
        pass


def dialogo(master):
    """Janela para ver/editar todos os caminhos de uma vez."""
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    win = tk.Toplevel(master)
    win.title("Caminhos dos programas")
    win.transient(master)
    win.geometry(f"{esc(860)}x{esc(470)}")
    ttk.Label(win, text="Estes caminhos valem para TODOS os programas deste computador. "
                        "Mudar aqui muda em todos (na próxima abertura de cada um).",
              wraplength=esc(820), justify="left").pack(anchor="w", padx=12, pady=(10, 2))
    ttk.Label(win, text=f"Arquivo: {arquivo_caminhos()}", foreground="#6b7280").pack(anchor="w", padx=12)

    corpo = ttk.Frame(win)
    corpo.pack(fill="both", expand=True, padx=12, pady=8)
    corpo.columnconfigure(1, weight=1)
    dados = carregar()
    vars_ = {}
    marcas = {}
    for i, (chave, (rotulo, tipo)) in enumerate(CHAVES.items()):
        ttk.Label(corpo, text=rotulo + ":").grid(row=i, column=0, sticky="w", pady=4, padx=(0, 8))
        v = tk.StringVar(value=dados.get(chave, ""))
        vars_[chave] = v
        ttk.Entry(corpo, textvariable=v).grid(row=i, column=1, sticky="ew", pady=4)

        def _procurar(c=chave, t=tipo, var=v):
            ini = var.get().strip()
            ini = (ini if os.path.isdir(ini) else os.path.dirname(ini)) if ini else ""
            novo = (filedialog.askdirectory(initialdir=ini or None) if t == "pasta"
                    else filedialog.askopenfilename(initialdir=ini or None))
            if novo:
                var.set(novo)
        ttk.Button(corpo, text="…", width=3, command=_procurar).grid(row=i, column=2, padx=4)
        m = ttk.Label(corpo, text="", width=3)
        m.grid(row=i, column=3)
        marcas[chave] = m

        def _marca(*_, c=chave, var=v, lbl=m):
            val = var.get().strip()
            lbl.config(text="" if not val else ("✔" if _existe(c, val) else "❌"),
                       foreground="#15803d" if val and _existe(c, val) else "#b91c1c")
        v.trace_add("write", _marca)
        _marca()

    def _gravar():
        novos = carregar()
        for chave, v in vars_.items():
            novos[chave] = v.get().strip()
        if salvar(novos):
            messagebox.showinfo("Caminhos", "Caminhos salvos.", parent=win)
            win.destroy()
        else:
            messagebox.showerror("Caminhos", "Não consegui gravar o arquivo de caminhos.", parent=win)

    barra = ttk.Frame(win)
    barra.pack(fill="x", padx=12, pady=(0, 10))
    ttk.Button(barra, text="📂 Abrir a pasta do arquivo",
               command=lambda: os.startfile(os.path.dirname(arquivo_caminhos())) if os.path.isdir(os.path.dirname(arquivo_caminhos())) else None
               ).pack(side="left")
    ttk.Button(barra, text="Cancelar", command=win.destroy).pack(side="right")
    ttk.Button(barra, text="💾 Salvar", command=_gravar).pack(side="right", padx=6)
    return win
