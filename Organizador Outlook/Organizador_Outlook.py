import re
import sys
import subprocess
import json
import queue
import threading
import time
import unicodedata
from datetime import datetime, timedelta
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext

sys.path.insert(0, str(Path(__file__).resolve().parent))     # acha o Tema_Outlook.py ao lado
import Tema_Outlook as Tema

NOME_PROGRAMA = "Organizador Outlook"
VERSAO = "2026.11.12"        # AAAA.MM.DD (acrescente .2, .3... se houver mais de uma no dia)
try:                         # versão, atualização e "Outros programas" (mesma família do Central PDF); opcional
    import cpdf_versao
except Exception:
    cpdf_versao = None

BASE_DIR = Path(__file__).resolve().parent
CONFIG_FILE = BASE_DIR / "CONFIGURACAO_OUTLOOK.json"
HISTORICO_FILE = BASE_DIR / "HISTORICO_OUTLOOK.json"
MAX_HISTORICO = 20              # organizações guardadas para desfazer

OL_MAIL = 43                    # OlObjectClass.olMail
OL_PASTA_ENTRADA = 6            # OlDefaultFolders.olFolderInbox
LIMITE_CORPO = 300_000          # caracteres do corpo analisados por e-mail

CAMPOS = {                      # chave -> rótulo exibido
    "assunto": "Assunto",
    "remetente": "Remetente",
    "destinatarios": "Destinatários",
    "anexos": "Nome dos anexos",
    "corpo": "Corpo do e-mail",
}
CAMPOS_PADRAO = {k: True for k in CAMPOS}

CONTA_PADRAO = "(conta padrão do Outlook)"   # nome que não existe: cai na Caixa de Entrada padrão

PERIODOS = {                  # rótulo -> dias (0 = sem limite)
    "Todos os e-mails": 0,
    "Últimos 30 dias": 30,
    "Últimos 90 dias": 90,
    "Últimos 6 meses": 180,
    "Último ano": 365,
}

# prefixo escrito na regra (de:Maria) -> campos onde aquele termo é procurado
PREFIXOS = {
    "assunto": ("assunto",),
    "de": ("remetente",), "remetente": ("remetente",),
    "para": ("destinatarios",), "destinatario": ("destinatarios",),
    "destinatarios": ("destinatarios",),
    "pessoa": ("remetente", "destinatarios"),
    "anexo": ("anexos",), "anexos": ("anexos",),
    "corpo": ("corpo",),
}
PREFIXO_CAMPO = re.compile(r"^([^\W\d_]+)\s*:\s*(.*)$", re.S)

SEPARADOR_TERMOS = re.compile(r"\s+(?:or|ou)\s+|[;|\n]", re.I)
SEPARADOR_E = re.compile(r"\s+and\s+", re.I)
PREFIXO_NAO = re.compile(r"^not\s+", re.I)
SEPARADOR_PASTAS = re.compile(r"[/\\>]")        # Clientes/Pessoa 1  ou  Clientes > Pessoa 1
LINHA_REGRA = re.compile(r"^\s*(?P<pasta>.+?)\s*[-–—]\s*REGRA\s*:\s*(?P<regra>.+?)\s*$", re.I)
CARACTERES_PROIBIDOS = set(':*?"<|')


# ──────────────────────────────────────────────────────────────────────────────
#  REGRAS (independentes do Outlook)
# ──────────────────────────────────────────────────────────────────────────────
def normalizar(texto: str) -> str:
    texto = unicodedata.normalize("NFD", str(texto or ""))
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", texto).casefold()


def dividir_regra(regra: str) -> list:
    """'Maria da Silva or 38292839' -> ['Maria da Silva', '38292839']"""
    return [t.strip() for t in SEPARADOR_TERMOS.split(regra or "") if t.strip()]


def compilar_termo(termo: str):
    """Número (CPF, CNPJ, processo...) casa com ou sem pontuação; texto casa sem
    acento/maiúscula e só como palavra inteira."""
    digitos = re.sub(r"\D", "", termo)
    if len(digitos) >= 5 and re.fullmatch(r"[\d.\-/\s]+", termo):
        padrao = r"(?<!\d)" + r"[.\-/ ]?".join(digitos) + r"(?!\d)"
    else:
        partes = [re.escape(p) for p in normalizar(termo).strip().split(" ")]
        padrao = r"(?<!\w)" + r"\s+".join(partes) + r"(?!\w)"
    return re.compile(padrao)


def separar_campo(termo: str):
    """'de:Maria' -> (('remetente',), 'Maria'); sem prefixo conhecido -> (None, termo)."""
    m = PREFIXO_CAMPO.match(termo)
    if m:
        campos = PREFIXOS.get(normalizar(m.group(1)))
        if campos:
            return campos, m.group(2).strip()
    return None, termo.strip()


def analisar_grupo(grupo: str):
    """'de:Maria and contrato and not cancelado'
    -> ([(('remetente',), 'Maria'), (None, 'contrato')], [(None, 'cancelado')])"""
    positivos, negativos = [], []
    for parte in SEPARADOR_E.split(grupo):
        parte = parte.strip()
        m = PREFIXO_NAO.match(parte)                    # not assunto:X
        negado = bool(m)
        campos, texto = separar_campo(parte[m.end():] if m else parte)
        m = PREFIXO_NAO.match(texto)                    # assunto:not X
        if m and not negado:
            negado, texto = True, texto[m.end():].strip()
        if texto:
            (negativos if negado else positivos).append((campos, texto))
    return positivos, negativos


def validar_grupos(regra: str) -> str:
    """Erro se alguma alternativa só tiver exclusões (`not`) e nenhum termo a procurar."""
    for grupo in dividir_regra(regra):
        if not analisar_grupo(grupo)[0]:
            return f"“{grupo}” só tem exclusão (not). Inclua ao menos um termo a procurar."
    return ""


def compilar_regras(regras: list) -> list:
    """[(pasta, [(texto do grupo, [(rx, campos|None)] que devem casar, [...] que não podem)])]"""
    compiladas = []
    for r in regras:
        grupos = []
        for grupo in dividir_regra(r["regra"]):
            positivos, negativos = analisar_grupo(grupo)
            if positivos:
                grupos.append((grupo, [(compilar_termo(t), c) for c, t in positivos],
                               [(compilar_termo(t), c) for c, t in negativos]))
        compiladas.append((r["pasta"], grupos))
    return compiladas


def casar(regras_compiladas: list, campos: list, obter):
    """Primeira regra (na ordem da lista) que casar vence. Dentro da regra, basta UMA
    alternativa (or); dentro da alternativa, todos os termos (and) precisam aparecer —
    cada um em qualquer campo — e nenhum termo `not` pode aparecer. Termo com prefixo
    (de:, para:, assunto:, corpo:, anexo:, pessoa:) só vale no campo indicado.
    `obter(campo)` devolve o texto do campo; é lido só quando necessário."""
    cache = {}

    def texto(campo):
        if campo not in cache:
            cache[campo] = normalizar(obter(campo))
        return cache[campo]

    def onde(termo):
        rx, restrito = termo
        return next((c for c in (restrito or campos) if rx.search(texto(c))), None)

    for pasta, grupos in regras_compiladas:
        for grupo, positivos, negativos in grupos:
            achados = [onde(t) for t in positivos]
            if None in achados or any(onde(t) for t in negativos):
                continue
            return pasta, grupo, achados[0]
    return None


def caminho_pasta(pasta: str) -> list:
    """'Clientes / Pessoa 1' -> ['Clientes', 'Pessoa 1']"""
    return [p.strip() for p in SEPARADOR_PASTAS.split(pasta) if p.strip()]


def validar_regra(pasta: str, regra: str) -> str:
    """Devolve mensagem de erro, ou '' se estiver tudo certo."""
    if not caminho_pasta(pasta):
        return "Informe o nome da pasta."
    if CARACTERES_PROIBIDOS & set(pasta):
        return 'O nome da pasta não pode ter  : * ? " < |'
    if not dividir_regra(regra):
        return "Informe ao menos um termo na regra."
    return ""


def validar_nome(nome: str, irmaos: set, editando: bool) -> str:
    """`irmaos`: nomes normalizados das pastas já existentes no mesmo nível."""
    partes = caminho_pasta(nome)
    if not partes:
        return "Informe o nome da pasta."
    if CARACTERES_PROIBIDOS & set(nome):
        return 'O nome não pode ter  : * ? " < |'
    if editando and SEPARADOR_PASTAS.search(nome):
        return "Na edição use só o nome da pasta, sem  /  ou  >."
    if len(partes) == 1 and normalizar(partes[0]) in irmaos:
        return "Já existe uma pasta com esse nome neste nível."
    return ""


# ──────────────────────────────────────────────────────────────────────────────
#  ÁRVORE DE PASTAS  [{"nome", "regra", "filhos": [...]}]
# ──────────────────────────────────────────────────────────────────────────────
def novo_no(nome: str, regra: str = "") -> dict:
    return {"nome": nome, "regra": regra, "filhos": []}


def inserir_caminho(lista: list, caminho: list, regra: str = "") -> dict:
    """Cria (ou reaproveita) cada nível de `caminho` dentro de `lista`; a regra vai no último."""
    no = None
    for i, nome in enumerate(caminho):
        no = next((n for n in lista if normalizar(n["nome"]) == normalizar(nome)), None)
        if no is None:
            no = novo_no(nome)
            lista.append(no)
        if i == len(caminho) - 1 and regra:
            no["regra"] = f"{no['regra']} or {regra}" if no["regra"] else regra
        lista = no["filhos"]
    return no


def arvore_de_lista(regras: list) -> list:
    """Formato antigo (lista plana com 'Pasta/Subpasta') -> árvore."""
    nos = []
    for r in regras:
        caminho = caminho_pasta(r["pasta"])
        if caminho:
            inserir_caminho(nos, caminho, r["regra"])
    return nos


def achatar(nos: list, prefixo: str = "") -> list:
    """Árvore -> regras na ordem de prioridade: subpastas antes da pasta-mãe
    (a regra mais específica vence); pasta sem regra não gera regra."""
    saida = []
    for n in nos:
        caminho = f"{prefixo}/{n['nome']}" if prefixo else n["nome"]
        saida += achatar(n["filhos"], caminho)
        if dividir_regra(n["regra"]):
            saida.append({"pasta": caminho, "regra": n["regra"]})
    return saida


def mesclar_arvore(nos: list, importadas: list) -> int:
    """Acrescenta em `nos` as pastas de `importadas` que ainda não existem (sem regra);
    as que já existem ficam como estão, com as regras. Devolve quantas foram criadas."""
    novas = 0
    for imp in importadas:
        no = next((n for n in nos if normalizar(n["nome"]) == normalizar(imp["nome"])), None)
        if no is None:
            no = novo_no(imp["nome"])
            nos.append(no)
            novas += 1
        novas += mesclar_arvore(no["filhos"], imp["filhos"])
    return novas


def limpar_arvore(nos) -> list:
    return [{"nome": str(n.get("nome", "")).strip(), "regra": str(n.get("regra", "")),
             "filhos": limpar_arvore(n.get("filhos", []))}
            for n in (nos if isinstance(nos, list) else [])
            if isinstance(n, dict) and str(n.get("nome", "")).strip()]


def carregar_config() -> dict:
    try:
        dados = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception:
        dados = {}
    if "pastas" in dados:
        pastas = limpar_arvore(dados["pastas"])
    else:                                           # configuração da versão anterior
        pastas = arvore_de_lista([r for r in dados.get("regras", [])
                                  if isinstance(r, dict) and "pasta" in r and "regra" in r])
    campos = dados.get("campos", {})
    if "pessoas" in campos:                         # versão anterior: remetente+destinatários juntos
        campos.setdefault("remetente", campos["pessoas"])
        campos.setdefault("destinatarios", campos["pessoas"])
    return {
        "pastas": pastas,
        "campos": {**CAMPOS_PADRAO, **{k: v for k, v in campos.items() if k in CAMPOS}},
        "conta": dados.get("conta", ""),
        "periodo": dados.get("periodo", 0) if dados.get("periodo", 0) in PERIODOS.values() else 0,
        "tema": dados.get("tema", "") if dados.get("tema", "") in Tema.PALETAS else "",
        "zoom": dados.get("zoom", 0) if dados.get("zoom", 0) in Tema.ZOOMS else 0,
    }


def carregar_historico() -> list:
    """Organizações já feitas, da mais antiga para a mais recente: [{quando, conta, itens}]."""
    try:
        dados = json.loads(HISTORICO_FILE.read_text(encoding="utf-8"))
    except Exception:
        return []
    return [h for h in dados if isinstance(h, dict) and h.get("itens")] if isinstance(dados, list) else []


def salvar_historico(historico: list):
    HISTORICO_FILE.write_text(json.dumps(historico[-MAX_HISTORICO:], ensure_ascii=False),
                              encoding="utf-8")


def registrar_historico(conta: str, itens: list):
    historico = carregar_historico()
    historico.append({"quando": datetime.now().strftime("%d/%m/%Y %H:%M"),
                      "conta": conta, "itens": itens})
    salvar_historico(historico)


def salvar_config(pastas: list, campos: dict, conta: str, periodo: int = 0, tema: str = "", zoom: int = 0):
    CONFIG_FILE.write_text(
        json.dumps({"pastas": pastas, "campos": campos, "conta": conta, "periodo": periodo,
                    "tema": tema, "zoom": zoom},
                   ensure_ascii=False, indent=2),
        encoding="utf-8")


# ──────────────────────────────────────────────────────────────────────────────
#  OUTLOOK (COM) — roda sempre em thread própria
# ──────────────────────────────────────────────────────────────────────────────
def abrir_outlook():
    import win32com.client
    return win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")


def listar_contas() -> list:
    ns = abrir_outlook()
    contas = []
    for i in range(1, ns.Stores.Count + 1):
        loja = ns.Stores.Item(i)
        try:
            loja.GetDefaultFolder(OL_PASTA_ENTRADA)
            contas.append(loja.DisplayName)
        except Exception:
            pass                                    # arquivo .pst sem caixa de entrada etc.
    return contas


def caixa_de_entrada(ns, conta: str):
    for i in range(1, ns.Stores.Count + 1):
        loja = ns.Stores.Item(i)
        if loja.DisplayName == conta:
            return loja.GetDefaultFolder(OL_PASTA_ENTRADA)
    return ns.GetDefaultFolder(OL_PASTA_ENTRADA)


def smtp_remetente(item) -> str:
    try:
        if item.SenderEmailType == "EX":
            usuario = item.Sender.GetExchangeUser()
            if usuario:
                return usuario.PrimarySmtpAddress
    except Exception:
        pass
    return item.SenderEmailAddress or ""


def ler_campo(item, campo: str) -> str:
    try:
        if campo == "assunto":
            return item.Subject or ""
        if campo == "corpo":
            return (item.Body or "")[:LIMITE_CORPO]
        if campo == "anexos":
            return " ".join(item.Attachments.Item(i).FileName
                            for i in range(1, item.Attachments.Count + 1))
        if campo == "remetente":
            return f"{item.SenderName or ''} {smtp_remetente(item)}"
        if campo == "destinatarios":
            partes = [item.To or "", item.CC or ""]
            for i in range(1, item.Recipients.Count + 1):
                partes.append(item.Recipients.Item(i).Address or "")
            return " ".join(partes)
    except Exception:
        pass
    return ""


def pasta_destino(entrada, caminho: str, cache: dict):
    """Cria (se faltar) cada nível do caminho dentro da Caixa de Entrada."""
    atual, chave = entrada, ""
    for nome in caminho_pasta(caminho):
        chave += "/" + normalizar(nome)
        if chave not in cache:
            try:
                cache[chave] = atual.Folders.Item(nome)
            except Exception:
                cache[chave] = atual.Folders.Add(nome)
        atual = cache[chave]
    return atual


def processar(conta, regras, campos, mover, fila, parar, dias=0):
    import pythoncom
    pythoncom.CoInitialize()
    registro = []
    try:
        ns = abrir_outlook()
        entrada = caixa_de_entrada(ns, conta)
        itens = entrada.Items
        total = itens.Count
        pastas, achados, movidos, erros, analisados, sem_desfazer = {}, 0, 0, 0, 0, 0

        corte, ordenado = None, False
        if dias:
            corte = datetime.now() - timedelta(days=dias)
            try:
                itens.Sort("[ReceivedTime]", False)     # crescente: o mais novo fica no fim
                ordenado = True
            except Exception:
                pass

        # de trás para frente: mover um item não desloca os índices ainda não lidos
        for n, i in enumerate(range(total, 0, -1), 1):
            if parar.is_set():
                break
            if n % 20 == 0 or n == total:
                fila.put(("prog", n, total))
            try:
                item = itens.Item(i)
                if item.Class != OL_MAIL:
                    continue
                if corte:
                    try:
                        rt = item.ReceivedTime
                        quando = datetime(rt.year, rt.month, rt.day, rt.hour, rt.minute)
                    except Exception:
                        quando = None
                    if quando and quando < corte:
                        if ordenado:
                            break                       # o resto é ainda mais antigo
                        continue
                analisados += 1
                resultado = casar(regras, campos, lambda c: ler_campo(item, c))
                if not resultado:
                    continue
                pasta, termo, campo = resultado
                achados += 1
                assunto = item.Subject or "(sem assunto)"       # lê antes de mover
                remetente = item.SenderName or ""
                try:
                    data = item.ReceivedTime.strftime("%d/%m/%Y %H:%M")
                except Exception:
                    data = ""
                situacao = "Encontrado"
                if mover:
                    movido = item.Move(pasta_destino(entrada, pasta, pastas))
                    movidos += 1
                    situacao = "Movido"
                    try:                                        # EntryID novo = como desfazer
                        registro.append({"id": movido.EntryID, "assunto": assunto, "pasta": pasta})
                    except Exception:
                        sem_desfazer += 1
                fila.put(("achado", (data, assunto, remetente, pasta, termo,
                                     CAMPOS[campo], situacao)))
            except Exception:
                erros += 1

        resumo = f"{analisados} e-mails analisados · {achados} casaram"
        if mover:
            resumo += f" · {movidos} movidos"
        if sem_desfazer:
            resumo += f" · {sem_desfazer} não poderão ser desfeitos"
        if erros:
            resumo += f" · {erros} com erro (ignorados)"
        if parar.is_set():
            resumo = "Interrompido. " + resumo
        fila.put(("fim", resumo))
    except Exception as e:
        fila.put(("erro", explicar_erro(e)))
    finally:
        if registro:                                            # mesmo se a execução caiu no meio
            try:
                registrar_historico(conta, registro)
            except Exception:
                pass
            fila.put(("historico",))
        pythoncom.CoUninitialize()


def desfazer(conta, itens, fila):
    """Devolve para a Caixa de Entrada os e-mails de uma organização anterior."""
    import pythoncom
    pythoncom.CoInitialize()
    try:
        ns = abrir_outlook()
        entrada = caixa_de_entrada(ns, conta)
        voltaram = faltaram = 0
        for n, it in enumerate(itens, 1):
            fila.put(("prog", n, len(itens)))
            try:
                ns.GetItemFromID(it["id"], entrada.StoreID).Move(entrada)
                voltaram += 1
                fila.put(("achado", ("", it["assunto"], "", it["pasta"], "", "", "Devolvido")))
            except Exception:
                faltaram += 1                                   # apagado ou movido depois
        resumo = f"{voltaram} e-mails devolvidos à Caixa de Entrada"
        if faltaram:
            resumo += f" · {faltaram} não encontrados (apagados ou movidos depois)"
        fila.put(("desfeito", resumo))
    except Exception as e:
        fila.put(("erro", explicar_erro(e)))
    finally:
        pythoncom.CoUninitialize()


def achar_pasta(entrada, caminho: str):
    """Pasta existente do caminho 'A/B' dentro da Caixa de Entrada, ou None."""
    atual = entrada
    for nome in caminho_pasta(caminho):
        try:
            atual = atual.Folders.Item(nome)
        except Exception:
            return None
    return atual


def mover_conteudo(pasta, destino):
    """Move os itens da pasta e de todas as subpastas para `destino`. -> (movidos, falhas)"""
    movidos = falhas = 0
    for i in range(pasta.Folders.Count, 0, -1):
        m, f = mover_conteudo(pasta.Folders.Item(i), destino)
        movidos, falhas = movidos + m, falhas + f
    itens = pasta.Items
    for i in range(itens.Count, 0, -1):
        try:
            itens.Item(i).Move(destino)
            movidos += 1
        except Exception:
            falhas += 1
    return movidos, falhas


def remover_pasta(entrada, caminho: str, modo: str):
    """modo 'mover': e-mails vão para a Caixa de Entrada e a pasta é excluída (só se tudo
    tiver sido movido). modo 'excluir': a pasta inteira vai para Itens Excluídos.
    -> (resumo, deu_certo)"""
    pasta = achar_pasta(entrada, caminho)
    if pasta is None:
        return "A pasta não existe no Outlook; nada foi excluído lá.", True
    if modo == "mover":
        movidos, falhas = mover_conteudo(pasta, entrada)
        if falhas:
            return (f"{movidos} e-mails movidos para a Caixa de Entrada, mas {falhas} não puderam "
                    "ser movidos. A pasta NÃO foi excluída no Outlook."), False
        pasta.Delete()
        return f"Pasta excluída no Outlook · {movidos} e-mails movidos para a Caixa de Entrada.", True
    pasta.Delete()
    return "Pasta excluída no Outlook, com os e-mails (estão em Itens Excluídos).", True


def ler_pastas(pasta):
    """Subpastas (recursivo) como [{'nome', 'filhos'}]. -> (árvore, quantas foram ignoradas
    por terem nome com caractere que o programa não aceita)"""
    arvore, ignoradas = [], 0
    for i in range(1, pasta.Folders.Count + 1):
        sub = pasta.Folders.Item(i)
        nome = str(sub.Name).strip()
        if not nome or SEPARADOR_PASTAS.search(nome) or CARACTERES_PROIBIDOS & set(nome):
            ignoradas += 1
            continue
        filhos, ign = ler_pastas(sub)
        arvore.append({"nome": nome, "filhos": filhos})
        ignoradas += ign
    return arvore, ignoradas


def importar_pastas_outlook(conta, fila):
    import pythoncom
    pythoncom.CoInitialize()
    try:
        entrada = caixa_de_entrada(abrir_outlook(), conta)
        fila.put(("pastas_outlook",) + ler_pastas(entrada))
    except Exception as e:
        fila.put(("erro", explicar_erro(e)))
    finally:
        pythoncom.CoUninitialize()


def excluir_pasta_outlook(conta, caminho, modo, fila):
    import pythoncom
    pythoncom.CoInitialize()
    try:
        entrada = caixa_de_entrada(abrir_outlook(), conta)
        resumo, _ = remover_pasta(entrada, caminho, modo)
        fila.put(("removida", resumo))
    except Exception as e:
        fila.put(("erro", explicar_erro(e)))
    finally:
        pythoncom.CoUninitialize()


def mover_pasta_no_outlook(entrada, antigo: str, pai_novo: str):
    """Move a pasta existente 'A/B' para dentro de `pai_novo` ('' = Caixa de Entrada).
    -> (resumo, deu_certo)"""
    pasta = achar_pasta(entrada, antigo)
    if pasta is None:
        return "A pasta não existe no Outlook; só a lista de regras foi alterada.", True
    destino = pasta_destino(entrada, pai_novo, {}) if caminho_pasta(pai_novo) else entrada
    pasta.MoveTo(destino)
    return "Pasta movida no Outlook, com os e-mails que estavam nela.", True


def mover_pasta_outlook(conta, antigo, pai_novo, fila):
    import pythoncom
    pythoncom.CoInitialize()
    try:
        entrada = caixa_de_entrada(abrir_outlook(), conta)
        resumo, _ = mover_pasta_no_outlook(entrada, antigo, pai_novo)
    except Exception as e:
        resumo = f"Não foi possível mover a pasta no Outlook (a lista de regras foi alterada): {e}"
    finally:
        pythoncom.CoUninitialize()
    fila.put(("removida", resumo))


def explicar_erro(e: Exception) -> str:
    if isinstance(e, ImportError):
        return "Falta o pywin32. Rode:  python -m pip install pywin32"
    return ("Não foi possível falar com o Outlook.\n"
            "Este programa funciona com o Outlook clássico (o \"novo Outlook\" não "
            "permite automação).\n\nDetalhe: " + str(e))


# ──────────────────────────────────────────────────────────────────────────────
#  INTERFACE
# ──────────────────────────────────────────────────────────────────────────────
class DialogoVisual(tk.Toplevel):
    """Escolha do tema e do zoom (como "Visual do programa" da Central). Aplicar reinicia o programa."""

    def __init__(self, pai, tema_atual, zoom_atual):
        super().__init__(pai)
        P, esc = Tema.PAL, Tema.esc
        self.title("Visual do programa")
        self.transient(pai)
        self.resizable(False, False)
        self.configure(bg=P["fundo"])
        self.resultado = None                       # (id do tema, zoom em %)
        self._ids = {Tema.PALETAS[t]["nome"]: t for t in Tema.ORDEM_TEMAS}

        corpo = ttk.Frame(self, padding=16)
        corpo.pack(fill="both", expand=True)
        ttk.Label(corpo, text="Visual do programa", style="Titulo.TLabel",
                  font=(Tema.FONTE, 17, "bold")).pack(anchor="w")
        ttk.Label(corpo, style="Sub.TLabel", wraplength=esc(520), justify="left",
                  text="Escolha o tema e o tamanho. Para valer em tudo, o programa reinicia "
                       "(as suas configurações são salvas antes)."
                  ).pack(anchor="w", pady=(2, 10))

        linha = ttk.Frame(corpo)
        linha.pack(fill="x")
        ttk.Label(linha, text="Tema:").pack(side="left")
        self.var_nome = tk.StringVar(value=Tema.PALETAS[tema_atual]["nome"])
        cb = ttk.Combobox(linha, textvariable=self.var_nome, state="readonly", width=24,
                          values=list(self._ids))
        cb.pack(side="left", padx=6)
        cb.bind("<<ComboboxSelected>>", lambda e: self._previa())
        self.lb_desc = ttk.Label(corpo, style="Suave.TLabel", wraplength=esc(520), justify="left")
        self.lb_desc.pack(anchor="w", pady=(6, 4))
        self.cv = tk.Canvas(corpo, width=esc(300), height=esc(46), highlightthickness=0, bg=P["fundo"])
        self.cv.pack(anchor="w")

        lz = ttk.Frame(corpo)
        lz.pack(fill="x", pady=(12, 0))
        ttk.Label(lz, text="Tamanho (zoom):").pack(side="left")
        valores = [f"{z}%" for z in Tema.ZOOMS]
        if f"{zoom_atual}%" not in valores:
            valores.append(f"{zoom_atual}%")
        self.var_zoom = tk.StringVar(value=f"{zoom_atual}%")
        ttk.Combobox(lz, textvariable=self.var_zoom, state="readonly", width=8,
                     values=valores).pack(side="left", padx=6)

        botoes = ttk.Frame(corpo)
        botoes.pack(fill="x", pady=(16, 0))
        ttk.Button(botoes, text="Cancelar", command=self.destroy).pack(side="right")
        ttk.Button(botoes, text="Aplicar e reiniciar", style="Accent.TButton",
                   command=self._ok).pack(side="right", padx=(0, 6))
        self.bind("<Escape>", lambda e: self.destroy())
        self._previa()

        self.update_idletasks()
        x = pai.winfo_rootx() + (pai.winfo_width() - self.winfo_width()) // 2
        y = pai.winfo_rooty() + (pai.winfo_height() - self.winfo_height()) // 3
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.grab_set()

    def _previa(self):
        p = Tema.PALETAS[self._ids[self.var_nome.get()]]
        self.lb_desc.config(text=p["desc"])
        self.cv.delete("all")
        w, h = Tema.esc(60), Tema.esc(44)
        for i, papel in enumerate(("nav", "fundo", "cartao", "acento", "texto")):
            self.cv.create_rectangle(i * (w + 4), 1, i * (w + 4) + w, h, fill=p[papel], outline=p["borda"])

    def _ok(self):
        self.resultado = (self._ids[self.var_nome.get()], int(self.var_zoom.get().rstrip("%")))
        self.destroy()


class DialogoPasta(tk.Toplevel):
    """Janela única para criar/editar uma pasta e a regra dela (um termo por linha)."""

    def __init__(self, pai, titulo, contexto, nome="", regra="", editando=False, irmaos=()):
        super().__init__(pai)
        self.title(titulo)
        self.transient(pai)
        self.resizable(False, False)
        self.resultado = None
        self._editando = editando
        self._irmaos = {normalizar(n) for n in irmaos}

        corpo = ttk.Frame(self, padding=14)
        corpo.pack(fill="both", expand=True)
        cinza = Tema.PAL["suave"]

        ttk.Label(corpo, text=contexto, foreground=cinza).pack(anchor="w")
        ttk.Label(corpo, text="Nome da pasta", font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(10, 2))
        self.var_nome = tk.StringVar(value=nome)
        self.ent = ttk.Entry(corpo, textvariable=self.var_nome, width=52)
        self.ent.pack(fill="x")
        if editando:
            ttk.Label(corpo, foreground=cinza, wraplength=420,
                      text="Renomear aqui cria uma pasta nova no Outlook na próxima organização; "
                           "a antiga não é alterada."
                      ).pack(anchor="w", pady=(2, 0))
        else:
            ttk.Label(corpo, foreground=cinza,
                      text="Dica:  Clientes/Pessoa 1  cria a pasta e a subpasta de uma vez."
                      ).pack(anchor="w", pady=(2, 0))

        ttk.Label(corpo, text="Regra — uma alternativa por linha", font=("Segoe UI", 9, "bold")
                  ).pack(anchor="w", pady=(10, 2))
        self.txt = tk.Text(corpo, width=52, height=6, wrap="word", relief="solid", borderwidth=1,
                           font=("Segoe UI", 10))
        self.txt.pack(fill="x")
        self.txt.insert("1.0", "\n".join(dividir_regra(regra)))
        ttk.Label(corpo, foreground=cinza, wraplength=420,
                  text="Basta casar com UMA linha (ou). Dentro da linha:\n"
                       "   Maria and contrato  →  precisa ter os dois\n"
                       "   Maria and not cancelado  →  tem Maria e não tem cancelado\n"
                       "   de:Maria and assunto:contrato  →  Maria só no remetente,\n"
                       "   contrato só no assunto\n"
                       "Termos: nome, CPF/CNPJ, processo, e-mail…  Vazio = só pasta-mãe."
                  ).pack(anchor="w", pady=(2, 0))

        linha = ttk.Frame(corpo)
        linha.pack(fill="x", pady=(6, 0))
        ttk.Label(linha, text="Restringir um termo a um campo:").pack(side="left")
        self.cb_campo = ttk.Combobox(linha, state="readonly", width=34, values=[
            "de:  (só no remetente)", "para:  (só nos destinatários)",
            "pessoa:  (remetente ou destinatário)", "assunto:  (só no assunto)",
            "corpo:  (só no corpo)", "anexo:  (só no nome dos anexos)"])
        self.cb_campo.pack(side="left", padx=(6, 0))
        self.cb_campo.bind("<<ComboboxSelected>>", self._inserir_prefixo)

        self.lb_erro = ttk.Label(corpo, foreground="#b00020")
        self.lb_erro.pack(anchor="w", pady=(6, 0))

        botoes = ttk.Frame(corpo)
        botoes.pack(fill="x", pady=(8, 0))
        ttk.Button(botoes, text="Cancelar", command=self.destroy).pack(side="right")
        ttk.Button(botoes, text="Salvar", command=self._salvar, default="active"
                   ).pack(side="right", padx=(0, 6))

        self.bind("<Escape>", lambda e: self.destroy())
        self.ent.bind("<Return>", lambda e: self._salvar())
        self.txt.bind("<Control-Return>", lambda e: (self._salvar(), "break")[1])

        self.update_idletasks()
        x = pai.winfo_rootx() + (pai.winfo_width() - self.winfo_width()) // 2
        y = pai.winfo_rooty() + (pai.winfo_height() - self.winfo_height()) // 3
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.grab_set()
        self.ent.focus_set()
        self.ent.icursor("end")

    def _inserir_prefixo(self, _=None):
        prefixo = self.cb_campo.get().split()[0]            # 'de:'
        self.cb_campo.set("")
        self.txt.insert("insert", prefixo)
        self.txt.focus_set()

    def _salvar(self):
        nome = self.var_nome.get().strip()
        erro = validar_nome(nome, self._irmaos, self._editando)
        if erro:
            self.lb_erro.config(text=erro)
            return
        erro = validar_grupos(self.txt.get("1.0", "end"))
        if erro:
            self.lb_erro.config(text=erro)
            return
        self.resultado = (nome, " or ".join(dividir_regra(self.txt.get("1.0", "end"))))
        self.destroy()


class DialogoExcluir(tk.Toplevel):
    """Pergunta o que fazer, além de tirar a pasta da lista de regras."""

    def __init__(self, pai, nome, subs):
        super().__init__(pai)
        self.title("Excluir pasta")
        self.transient(pai)
        self.resizable(False, False)
        self.resultado = None                       # 'lista' | 'mover' | 'excluir'
        self.var = tk.StringVar(value="lista")

        corpo = ttk.Frame(self, padding=14)
        corpo.pack(fill="both", expand=True)
        titulo = f"Excluir “{nome}”" + (f" e suas {subs} subpasta(s)" if subs else "")
        ttk.Label(corpo, text=titulo + " da lista de regras.",
                  font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Label(corpo, text="E a pasta que já existe no Outlook?").pack(anchor="w", pady=(10, 4))
        for valor, texto in (
                ("lista", "Só tirar da lista de regras (não mexe no Outlook)"),
                ("mover", "Excluir também a pasta no Outlook e MOVER os e-mails\n"
                          "dela para a Caixa de Entrada"),
                ("excluir", "Excluir também a pasta no Outlook e os E-MAILS dentro dela\n"
                            "(vão para Itens Excluídos, dá para recuperar de lá)")):
            ttk.Radiobutton(corpo, text=texto, value=valor, variable=self.var).pack(
                anchor="w", pady=2)
        ttk.Label(corpo, style="Suave.TLabel", wraplength=430,
                  text="As duas últimas opções valem para tudo o que estiver na pasta e nas subpastas "
                       "no Outlook, inclusive e-mails que você colocou lá manualmente."
                  ).pack(anchor="w", pady=(8, 0))

        botoes = ttk.Frame(corpo)
        botoes.pack(fill="x", pady=(12, 0))
        ttk.Button(botoes, text="Cancelar", command=self.destroy).pack(side="right")
        ttk.Button(botoes, text="Excluir", command=self._ok, default="active"
                   ).pack(side="right", padx=(0, 6))
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<Return>", lambda e: self._ok())

        self.update_idletasks()
        x = pai.winfo_rootx() + (pai.winfo_width() - self.winfo_width()) // 2
        y = pai.winfo_rooty() + (pai.winfo_height() - self.winfo_height()) // 3
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.grab_set()

    def _ok(self):
        self.resultado = self.var.get()
        self.destroy()


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        cfg = carregar_config()
        self._tema_cfg, self._zoom_cfg = cfg["tema"], cfg["zoom"]
        Tema.definir(cfg["tema"], cfg["zoom"])
        Tema.aplicar_tema(root)                 # mesmo visual da Central de PDFs
        root.title("Organizador de E-mails do Outlook")
        largura = min(Tema.esc(1180), root.winfo_screenwidth() - 40)
        altura = max(560, min(Tema.esc(800), root.winfo_screenheight() - 90))   # cabe em telas baixas
        root.geometry(f"{largura}x{altura}")
        root.minsize(min(Tema.esc(1000), largura), min(Tema.esc(700), altura))
        self.pastas = cfg["pastas"]
        self.fila = queue.Queue()
        self.parar = threading.Event()
        self.ocupado = False
        self._chaves = {}                       # iid -> caminho normalizado (lembra pastas recolhidas)

        self.var_conta = tk.StringVar(value=cfg["conta"] or CONTA_PADRAO)
        self.var_periodo = tk.StringVar(
            value=next(r for r, d in PERIODOS.items() if d == cfg["periodo"]))
        self._desfazendo = False
        self.var_campos = {k: tk.BooleanVar(value=bool(cfg["campos"][k])) for k in CAMPOS}
        self.var_status = tk.StringVar(value="Pronto.")

        self._montar()
        self._atualizar_arvore()
        self._atualizar_desfazer()
        self._poll()
        # Não fala com o Outlook ao abrir: ele só é chamado quando você clica numa ação
        # (Simular, Organizar, Desfazer, Ler pastas, Listar contas...).

    # ── layout: mesmo visual da Central de PDFs (menu lateral, cabeçalho, cartões, log colorido) ──
    TELAS = (   # chave, ícone, rótulo do menu, subtítulo do menu, título da tela, descrição da tela
        ("pastas", "📁", "Pastas e Regras", "Monte a árvore e as regras",
         "Pastas e Regras",
         "Monte a lista de pastas e a regra de cada uma. A regra diz quais e-mails da Caixa de Entrada "
         "vão para aquela pasta."),
        ("organizar", "▶", "Organizar", "Simular, mover e desfazer",
         "Organizar",
         "Simule para ver o que seria movido e, se estiver certo, organize. "
         "Dá para desfazer a última organização."),
    )
    AJUDA_REGRA = (
        ("Maria and contrato", "precisa ter os dois termos (em qualquer campo)"),
        ("Maria and not cancelado", "tem Maria e não tem “cancelado”"),
        ("de:Maria and assunto:contrato", "restringe cada termo a um campo: de: para: pessoa: assunto: corpo: anexo:"),
        ("uma regra por linha", "cada linha é uma alternativa (ou): basta casar com uma delas"),
    )
    NOTA_REGRA = ("CPF/CNPJ casam com ou sem pontuação · nomes ignoram acento e maiúscula · "
                  "subpasta: escreva Clientes/Pessoa 1 no nome")

    def _tooltip(self, widget, texto):
        Tema.Tooltip(widget, texto)
        return widget

    def _montar(self):
        P, esc, FONTE = Tema.PAL, Tema.esc, Tema.FONTE
        self._nav_itens = {}
        self._ativa = None

        # barra lateral
        self.nav = tk.Frame(self.root, bg=P["nav"], width=esc(230))
        self.nav.pack(side="left", fill="y")
        self.nav.pack_propagate(False)
        tk.Label(self.nav, text="📧  Organizador", bg=P["nav"], fg=P["nav_marca"],
                 font=(FONTE, 14, "bold"), anchor="w").pack(fill="x", padx=16, pady=(16, 0))
        tk.Label(self.nav, text="E-mails do Outlook · Regras", bg=P["nav"], fg=P["nav_titulo"],
                 font=(FONTE, 9), anchor="w").pack(fill="x", padx=16, pady=(0, 10))
        tk.Label(self.nav, text="O QUE VOCÊ QUER FAZER?", bg=P["nav"], fg=P["nav_titulo"],
                 font=(FONTE, 8, "bold"), anchor="w").pack(fill="x", padx=16, pady=(0, 3))
        self.menu_frame = tk.Frame(self.nav, bg=P["nav"])
        self.menu_frame.pack(fill="x")
        for chave, icone, rotulo, sub, _t, _d in self.TELAS:
            self._criar_item_menu(chave, rotulo, icone, sub)
        tk.Label(self.nav, text="Ctrl+S salva", bg=P["nav"], fg=P["nav_titulo"],
                 font=(FONTE, 8)).pack(side="bottom", pady=(2, 8))
        lbl_visual = tk.Label(self.nav, text="🎨  Visual do programa", bg=P["nav"], fg=P["nav_texto"],
                              font=(FONTE, 9), cursor="hand2", anchor="w", padx=16, pady=6)
        lbl_visual.pack(side="bottom", fill="x")
        lbl_visual.bind("<Button-1>", lambda e: self._abrir_visual())
        lbl_visual.bind("<Enter>", lambda e: lbl_visual.config(bg=P["nav_hover"]))
        lbl_visual.bind("<Leave>", lambda e: lbl_visual.config(bg=P["nav"]))

        if cpdf_versao is not None:
            for _txt, _cmd in (("ℹ  Versão e atualização", lambda: cpdf_versao.dialogo_sobre(self.root, NOME_PROGRAMA, VERSAO, str(BASE_DIR))),
                               ("💬  Sugestão", lambda: cpdf_versao.abrir_sugestao(NOME_PROGRAMA, VERSAO))):
                _l = tk.Label(self.nav, text=_txt, bg=P["nav"], fg=P["nav_texto"], font=(FONTE, 9), cursor="hand2", anchor="w", padx=16, pady=6)
                _l.pack(side="bottom", fill="x")
                _l.bind("<Button-1>", lambda e, c=_cmd: c())
                _l.bind("<Enter>", lambda e, w=_l: w.config(bg=P["nav_hover"]))
                _l.bind("<Leave>", lambda e, w=_l: w.config(bg=P["nav"]))

        # lado direito
        direita = ttk.Frame(self.root)
        direita.pack(side="left", fill="both", expand=True)
        faixa = ttk.Frame(direita)
        faixa.pack(fill="x", padx=16, pady=(4, 0))
        ttk.Label(faixa, style="Suave.TLabel",
                  text="O Outlook só é aberto quando você clica numa ação "
                       "(Simular, Organizar, Ler pastas, Listar contas…)").pack(side="left")

        # conta: vale para todas as telas (como a planilha global da Central)
        barra_conta = ttk.Frame(direita)
        barra_conta.pack(fill="x", padx=16, pady=(12, 0))
        ttk.Label(barra_conta, text="Conta do Outlook (vale para todas as telas):",
                  style="Suave.TLabel").pack(side="left")
        linha_conta = ttk.Frame(direita)
        linha_conta.pack(fill="x", padx=16, pady=(2, 4))
        self.cb_conta = ttk.Combobox(linha_conta, textvariable=self.var_conta, state="readonly",
                                     values=[CONTA_PADRAO])
        self.cb_conta.pack(side="left", fill="x", expand=True)
        self.cb_conta.bind("<<ComboboxSelected>>", lambda e: self._salvar())
        self._tooltip(self.cb_conta, "Deixe “conta padrão” se você só tem uma conta no Outlook.\n"
                                     "Clique em Listar contas para escolher outra.")
        bt_contas = ttk.Button(linha_conta, text="🔄 Listar contas", style="Barra.TButton",
                               command=self._listar_contas)
        bt_contas.pack(side="left", padx=(6, 0))
        self._tooltip(bt_contas, "Pergunta ao Outlook quais contas existem.\n"
                                 "Abre o Outlook, mas não organiza nada.")
        ttk.Separator(direita).pack(fill="x", padx=16)

        # cabeçalho da tela
        cab = ttk.Frame(direita)
        cab.pack(fill="x", padx=16, pady=(10, 4))
        # a fonte vai direto no rótulo: o "*Font" do tema sobrepõe a do estilo nos rótulos ttk
        self.lbl_titulo = ttk.Label(cab, text="", style="Titulo.TLabel", font=(FONTE, 17, "bold"))
        self.lbl_titulo.pack(anchor="w")
        self.lbl_desc = ttk.Label(cab, text="", style="Sub.TLabel", wraplength=esc(800), justify="left")
        self.lbl_desc.pack(anchor="w")

        # rodapé (empacotado antes da área: nunca é cortado em telas baixas)
        rodape = ttk.Frame(direita)
        rodape.pack(side="bottom", fill="x", padx=16, pady=(4, 10))
        ttk.Label(rodape, text="As configurações também são salvas ao fechar o programa.",
                  style="Suave.TLabel").pack(side="left")
        self.btn_salvar = ttk.Button(rodape, text="💾 Salvar configurações", command=self._salvar_clicado)
        self.btn_salvar.pack(side="right")

        self.area = ttk.Frame(direita)
        self.area.pack(fill="both", expand=True, padx=8)
        self._telas = {chave: ttk.Frame(self.area) for chave, *_ in self.TELAS}
        self._montar_aba_pastas(self._telas["pastas"])
        self._montar_aba_organizar(self._telas["organizar"])

        self.root.protocol("WM_DELETE_WINDOW", self._ao_fechar)
        self.root.bind("<Control-s>", lambda e: self._salvar_atalho())
        self.mostrar("pastas")

    # menu lateral (mesma mecânica da Central: item clicável, passa-mouse e item ativo)
    def _criar_item_menu(self, chave, rotulo, icone, sub=""):
        P, FONTE = Tema.PAL, Tema.FONTE
        lin = tk.Frame(self.menu_frame, bg=P["nav"], cursor="hand2")
        lin.pack(fill="x", padx=8, pady=1)
        lbl = tk.Label(lin, text=f"{icone}  {rotulo}", bg=P["nav"], fg=P["nav_texto"], font=(FONTE, 10),
                       anchor="w", padx=10, pady=6 if not sub else 2, cursor="hand2")
        lbl.pack(fill="x")
        extra = []
        if sub:
            l2 = tk.Label(lin, text=sub, bg=P["nav"], fg=P["nav_titulo"], font=(FONTE, 8),
                          anchor="w", padx=34, pady=0, cursor="hand2")
            l2.pack(fill="x", pady=(0, 4))
            extra.append(l2)
        for w in (lin, lbl, *extra):
            w.bind("<Button-1>", lambda e, k=chave: self.mostrar(k))
            w.bind("<Enter>", lambda e, k=chave: self._hover(k, True))
            w.bind("<Leave>", lambda e, k=chave: self._hover(k, False))
        self._nav_itens[chave] = (lin, lbl, *extra)

    def _hover(self, chave, entrou):
        if chave == self._ativa or chave not in self._nav_itens:
            return
        cor = Tema.PAL["nav_hover"] if entrou else Tema.PAL["nav"]
        for w in self._nav_itens[chave]:
            w.configure(bg=cor)

    def _destacar_ativa(self):
        P, FONTE = Tema.PAL, Tema.FONTE
        for chave, widgets in self._nav_itens.items():
            ativo = chave == self._ativa
            for w in widgets:
                w.configure(bg=P["nav_ativo"] if ativo else P["nav"])
            widgets[1].configure(fg=P["nav_ativo_txt"] if ativo else P["nav_texto"],
                                 font=(FONTE, 10, "bold") if ativo else (FONTE, 10))
            for w in widgets[2:]:
                w.configure(fg=P["nav_sub_ativo"] if ativo else P["nav_titulo"])

    def mostrar(self, chave):
        for tela in self._telas.values():
            tela.pack_forget()
        self._telas[chave].pack(fill="both", expand=True)
        self._ativa = chave
        info = next(t for t in self.TELAS if t[0] == chave)
        self.lbl_titulo.config(text=info[4])
        self.lbl_desc.config(text=info[5])
        self._destacar_ativa()

    def _montar_aba_pastas(self, aba):
        P = Tema.PAL
        pad = {"padx": 8, "pady": 5}
        # a ajuda fica embaixo e é empacotada primeiro: a lista é que encolhe em telas baixas
        ajuda = Tema.AjudaRecolhivel(aba, "Como escrever a regra", self.AJUDA_REGRA, self.NOTA_REGRA, aberto=False)
        ajuda.pack(side="bottom", fill="x", padx=8, pady=(0, 6))
        box = ttk.LabelFrame(aba, text=" Pastas e Regras ")
        box.pack(fill="both", expand=True, **pad)

        barra = ttk.Frame(box)
        barra.pack(fill="x", padx=5, pady=(5, 0))
        self.bt_nova = ttk.Button(barra, text="➕ Pasta", style="Barra.TButton", command=self._nova)
        self.bt_sub = ttk.Button(barra, text="➕ Subpasta", style="Barra.TButton", command=self._nova_sub)
        self.bt_editar = ttk.Button(barra, text="✏️ Editar", style="Barra.TButton", command=self._editar)
        self.bt_excluir = ttk.Button(barra, text="🗑 Excluir", style="Barra.TButton", command=self._excluir)
        self.bt_sobe = ttk.Button(barra, text="▲", width=3, style="Barra.TButton", command=lambda: self._mover(-1))
        self.bt_desce = ttk.Button(barra, text="▼", width=3, style="Barra.TButton", command=lambda: self._mover(1))
        for bt in (self.bt_nova, self.bt_sub, self.bt_editar, self.bt_excluir):
            bt.pack(side="left", padx=(0, 4))
        self.bt_sobe.pack(side="left", padx=(8, 4))
        self.bt_desce.pack(side="left")
        bt_colar = ttk.Button(barra, text="📋 Colar várias linhas…", style="Barra.TButton", command=self._importar)
        bt_colar.pack(side="right")
        self.bt_ler = ttk.Button(barra, text="📥 Ler pastas do Outlook", style="Barra.TButton",
                                 command=self._ler_pastas_outlook)
        self.bt_ler.pack(side="right", padx=(0, 6))
        self._tooltip(self.bt_nova, "Cria uma pasta no nível principal (dentro da Caixa de Entrada).")
        self._tooltip(self.bt_sub, "Cria uma subpasta dentro da pasta selecionada.")
        self._tooltip(self.bt_editar, "Edita o nome e a regra da pasta selecionada.\n"
                                      "Atalho: dois cliques na pasta, Enter ou F2.")
        self._tooltip(self.bt_excluir, "Tira a pasta da lista. Pergunta se também exclui a pasta\n"
                                       "no Outlook e o que fazer com os e-mails dela.")
        self._tooltip(self.bt_sobe, "Sobe a pasta na ordem de prioridade (a primeira que casar vence).")
        self._tooltip(self.bt_desce, "Desce a pasta na ordem de prioridade.")
        self._tooltip(bt_colar, "Cola várias regras de uma vez, uma por linha:\n"
                                "Maria - REGRA: Maria da Silva Souza or 38292839")
        self._tooltip(self.bt_ler, "Traz para a lista as subpastas que já existem na Caixa de Entrada\n"
                                   "do Outlook, sem regra. Depois é só dar dois cliques e escrever a regra.")

        corpo = ttk.Frame(box)
        corpo.pack(fill="both", expand=True, padx=5, pady=5)
        self.tv = ttk.Treeview(corpo, columns=("regra",), show="tree headings",
                               height=8, selectmode="browse")
        self.tv.heading("#0", text="Pasta (no Outlook, dentro da Caixa de Entrada)")
        self.tv.heading("regra", text="Regra — qualquer uma das alternativas (or); and / not dentro de cada uma")
        self.tv.column("#0", width=300, stretch=False)
        self.tv.column("regra", width=420)
        self.tv.tag_configure("vazia", foreground=P["suave"])
        rol = ttk.Scrollbar(corpo, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=rol.set)
        self.tv.pack(side="left", fill="both", expand=True)
        rol.pack(side="left", fill="y")

        self.tv.bind("<Double-1>", self._duplo_clique)
        self.tv.bind("<Return>", lambda e: self._editar())
        self.tv.bind("<F2>", lambda e: self._editar())
        self.tv.bind("<Delete>", lambda e: self._excluir())
        self.tv.bind("<Button-3>", self._menu_contexto)
        self.tv.bind("<<TreeviewSelect>>", lambda e: self._estado_botoes())
        self.tv.tag_configure("alvo", background=P["selecao"], foreground=P["texto"])
        self.tv.bind("<ButtonPress-1>", self._arrasto_inicio, add="+")
        self.tv.bind("<B1-Motion>", self._arrasto_mover, add="+")
        self.tv.bind("<ButtonRelease-1>", self._arrasto_fim, add="+")
        self._arrasto = None                                # {'iid', 'x', 'y', 'ativo', 'alvo'}

        self.lb_dica = ttk.Label(
            box, style="Suave.TLabel", justify="left",
            text="Dois cliques numa pasta edita a regra · dois cliques no vazio cria uma pasta · "
                 "arraste uma pasta para cima de outra para mudar a hierarquia · botão direito abre mais opções")
        self.lb_dica.pack(anchor="w", padx=10, pady=(0, 5))

        self.menu = tk.Menu(self.root, tearoff=0)
        self.menu.add_command(label="Editar pasta e regra", command=self._editar)
        self.menu.add_command(label="Nova subpasta aqui", command=self._nova_sub)
        self.menu.add_command(label="Nova pasta (nível principal)", command=self._nova)
        self.menu.add_separator()
        self.menu.add_command(label="Subir", command=lambda: self._mover(-1))
        self.menu.add_command(label="Descer", command=lambda: self._mover(1))
        self.menu.add_separator()
        self.menu.add_command(label="Excluir", command=self._excluir)

    def _montar_aba_organizar(self, aba):
        P = Tema.PAL
        pad = {"padx": 8, "pady": 5}

        frm_campos = ttk.LabelFrame(aba, text=" Onde procurar (padrão, para termos sem prefixo) ")
        frm_campos.pack(fill="x", **pad)
        linha = ttk.Frame(frm_campos)
        linha.pack(fill="x", padx=5, pady=5)
        for k, rotulo in CAMPOS.items():
            ttk.Checkbutton(linha, text=rotulo, variable=self.var_campos[k],
                            command=self._salvar).pack(side="left", padx=(5, 14))

        frm_periodo = ttk.LabelFrame(aba, text=" Período ")
        frm_periodo.pack(fill="x", **pad)
        ttk.Label(frm_periodo, text="Analisar e-mails de:").pack(side="left", **pad)
        cb_periodo = ttk.Combobox(frm_periodo, textvariable=self.var_periodo, state="readonly",
                                  width=20, values=list(PERIODOS))
        cb_periodo.pack(side="left", **pad)
        cb_periodo.bind("<<ComboboxSelected>>", lambda e: self._salvar())
        self._tooltip(cb_periodo, "Limita a busca aos e-mails recentes. Em caixas grandes\n"
                                  "fica bem mais rápido.")

        acoes = ttk.Frame(aba)
        acoes.pack(pady=5)
        self.bt_simular = ttk.Button(acoes, text="🔎 Simular (não move nada)",
                                     command=lambda: self._iniciar(False))
        self.bt_simular.pack(side="left", padx=3)
        self.bt_mover = ttk.Button(acoes, text="Organizar (mover e-mails)", style="Accent.TButton",
                                   command=lambda: self._iniciar(True))
        self.bt_mover.pack(side="left", padx=3)
        self.bt_parar = ttk.Button(acoes, text="⏹ Parar", command=self.parar.set, state="disabled")
        self.bt_parar.pack(side="left", padx=3)
        self.bt_desfazer = ttk.Button(acoes, text="↩ Desfazer última organização", style="Perigo.TButton",
                                      command=self._desfazer, state="disabled")
        self.bt_desfazer.pack(side="left", padx=3)
        self._tooltip(self.bt_simular, "Mostra o que seria movido, sem mexer em nenhum e-mail.\n"
                                       "Faça sempre antes de Organizar.")
        self._tooltip(self.bt_mover, "Move para as pastas os e-mails da Caixa de Entrada que casarem.\n"
                                     "Pastas que não existem são criadas. Nada é apagado.")
        self._tooltip(self.bt_desfazer, "Devolve para a Caixa de Entrada os e-mails da última organização\n"
                                        "(guarda as 20 últimas).")
        self.barra = ttk.Progressbar(aba, mode="determinate")
        self.barra.pack(fill="x", padx=8, pady=(0, 5))

        # status e log ficam embaixo (empacotados antes); o resultado ocupa o que sobrar
        self.log_box = scrolledtext.ScrolledText(
            aba, height=5, state="disabled", bg=P["log_bg"], fg=P["log_fg"], font=("Consolas", 9),
            relief="flat", padx=8, pady=6, insertbackground=P["log_fg"], highlightthickness=1,
            highlightbackground=P["borda"], highlightcolor=P["borda"])
        for tag, cor in (("ok", P["log_ok"]), ("erro", P["log_erro"]), ("aviso", P["log_aviso"]),
                         ("info", P["log_info"])):
            self.log_box.tag_configure(tag, foreground=cor)
        self.log_box.tag_configure("fim", foreground=P["log_ok"], font=("Consolas", 9, "bold"))
        self.log_box.pack(side="bottom", fill="x", padx=8, pady=(5, 6))
        barra_status = ttk.Frame(aba)
        barra_status.pack(side="bottom", fill="x", padx=8)
        ttk.Label(barra_status, textvariable=self.var_status, style="Suave.TLabel").pack(side="left")
        ttk.Button(barra_status, text="🧹 Limpar", style="Barra.TButton",
                   command=self._limpar_log).pack(side="right")
        self.var_status.trace_add("write", self._espelhar_status)

        frm_res = ttk.LabelFrame(aba, text=" Resultado ")
        frm_res.pack(fill="both", expand=True, **pad)
        cols = (("data", "Data", 105), ("assunto", "Assunto", 230), ("de", "De", 130),
                ("pasta", "Pasta", 110), ("termo", "Casou com", 130),
                ("campo", "Em", 95), ("sit", "Situação", 75))
        self.tv_res = ttk.Treeview(frm_res, columns=[c[0] for c in cols], show="headings",
                                   height=6)
        for chave, titulo, larg in cols:
            self.tv_res.heading(chave, text=titulo)
            self.tv_res.column(chave, width=larg, minwidth=50)
        rolagem = ttk.Scrollbar(frm_res, orient="vertical", command=self.tv_res.yview)
        self.tv_res.configure(yscrollcommand=rolagem.set)
        self.tv_res.pack(side="left", fill="both", expand=True, padx=(5, 0), pady=5)
        rolagem.pack(side="left", fill="y", pady=5)

    _TAGS_LOG = (("✅", "fim"), ("⏹", "aviso"), ("Interrompido", "aviso"), ("Não foi possível", "erro"),
                 ("Erro", "erro"), ("Analisando", "info"), ("Lendo", "info"), ("Excluindo", "info"),
                 ("Movendo", "info"), ("Desfazendo", "info"))

    def _espelhar_status(self, *_):
        """Cada mensagem da barra de status também vai para o log, colorida e com a hora."""
        texto = self.var_status.get()
        if not texto or texto == "Pronto.":
            return
        tag = next((t for s, t in self._TAGS_LOG if s in texto), None)
        self.log_box.config(state="normal")
        self.log_box.insert("end", f"{datetime.now():%H:%M:%S}  {texto}\n", tag or ())
        self.log_box.see("end")
        self.log_box.config(state="disabled")

    def _limpar_log(self):
        self.log_box.config(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.config(state="disabled")

    def _salvar_clicado(self):
        self._salvar()
        messagebox.showinfo("Sucesso", "Todas as configurações atuais foram salvas!")

    def _salvar_atalho(self):
        self._salvar()
        self.var_status.set("💾 Configurações salvas.")

    def _ao_fechar(self):
        self._salvar()
        self.root.destroy()

    # ── visual (tema e zoom, como em "Visual do programa" da Central) ─────────
    def _abrir_visual(self):
        dlg = DialogoVisual(self.root, Tema.tema_atual(), Tema.zoom_usuario())
        self.root.wait_window(dlg)
        if dlg.resultado:
            self._aplicar_visual(*dlg.resultado)

    def _aplicar_visual(self, tema, zoom):
        """O novo visual vale reiniciando o programa (assim tudo muda por igual)."""
        self._tema_cfg, self._zoom_cfg = tema, zoom
        self._salvar()
        try:
            subprocess.Popen([sys.executable] + sys.argv)
        except Exception as e:
            messagebox.showerror("Visual", f"Salvei a escolha, mas não consegui reiniciar sozinho:\n{e}\n\n"
                                           "Feche e abra o programa de novo.")
            return
        self.root.destroy()

    # ── árvore ────────────────────────────────────────────────────────────────
    def _atualizar_arvore(self, selecionar=None):
        fechados = {self._chaves[i] for i in self._chaves
                    if self.tv.exists(i) and not self.tv.item(i, "open")}
        self.tv.delete(*self.tv.get_children())
        self._chaves = {}
        self._preencher(self.pastas, "", (), fechados)
        if selecionar and self.tv.exists(selecionar):
            self.tv.selection_set(selecionar)
            self.tv.focus(selecionar)
            self.tv.see(selecionar)
        self._estado_botoes()

    def _preencher(self, nos, pai, prefixo, fechados):
        for i, n in enumerate(nos):
            iid = f"{pai}/{i}" if pai else str(i)
            chave = prefixo + (normalizar(n["nome"]),)
            termos = dividir_regra(n["regra"])
            if termos:
                texto = "   •   ".join(termos)
            elif n["filhos"]:
                texto = "(só pasta-mãe — sem regra)"
            else:
                texto = "(sem regra ainda — dois cliques para adicionar)"
            self.tv.insert(pai, "end", iid=iid, text=n["nome"], values=(texto,),
                           open=chave not in fechados, tags=() if termos else ("vazia",))
            self._chaves[iid] = chave
            self._preencher(n["filhos"], iid, chave, fechados)

    def _selecionada(self):
        sel = self.tv.selection()
        return sel[0] if sel else None

    def _achar(self, iid):
        """iid '0/2' -> (nó, lista que o contém, índice)."""
        lista, no, idx = self.pastas, None, 0
        for parte in iid.split("/"):
            idx = int(parte)
            no = lista[idx]
            pai_lista = lista
            lista = no["filhos"]
        return no, pai_lista, idx

    def _iid_de(self, alvo, nos=None, prefixo=""):
        for i, n in enumerate(self.pastas if nos is None else nos):
            iid = f"{prefixo}/{i}" if prefixo else str(i)
            if n is alvo:
                return iid
            achou = self._iid_de(alvo, n["filhos"], iid)
            if achou:
                return achou
        return None

    def _estado_botoes(self):
        estado = "normal" if self._selecionada() else "disabled"
        for bt in (self.bt_sub, self.bt_editar, self.bt_excluir, self.bt_sobe, self.bt_desce):
            bt.config(state=estado)

    def _salvar(self):
        try:
            salvar_config(self.pastas, {k: v.get() for k, v in self.var_campos.items()},
                          self.var_conta.get(), PERIODOS.get(self.var_periodo.get(), 0),
                          self._tema_cfg, self._zoom_cfg)
        except Exception as e:
            self.var_status.set(f"Não foi possível salvar a configuração: {e}")

    # ── ações sobre as pastas ─────────────────────────────────────────────────
    def _dialogo(self, titulo, contexto, nome="", regra="", editando=False, irmaos=()):
        dlg = DialogoPasta(self.root, titulo, contexto, nome, regra, editando, irmaos)
        self.root.wait_window(dlg)
        return dlg.resultado

    def _criar(self, lista, titulo, contexto):
        res = self._dialogo(titulo, contexto, irmaos=[n["nome"] for n in lista])
        if not res:
            return
        nome, regra = res
        no = inserir_caminho(lista, caminho_pasta(nome), regra)
        self._salvar()
        self._atualizar_arvore(self._iid_de(no))

    def _nova(self):
        self._criar(self.pastas, "Nova pasta", "Será criada dentro da Caixa de Entrada.")

    def _nova_sub(self):
        iid = self._selecionada()
        if not iid:
            return
        no, _, _ = self._achar(iid)
        self._criar(no["filhos"], "Nova subpasta", f"Subpasta de:  {no['nome']}")

    def _editar(self):
        iid = self._selecionada()
        if not iid:
            return
        no, lista, _ = self._achar(iid)
        res = self._dialogo("Editar pasta e regra", "Clique em Salvar para aplicar.",
                            no["nome"], no["regra"], True,
                            [n["nome"] for n in lista if n is not no])
        if res:
            no["nome"], no["regra"] = res
            self._salvar()
            self._atualizar_arvore(iid)

    def _excluir(self):
        iid = self._selecionada()
        if not iid:
            return
        no, lista, idx = self._achar(iid)
        if self.ocupado:
            return
        subs = sum(1 for _ in self._descendentes(no))
        dlg = DialogoExcluir(self.root, no["nome"], subs)
        self.root.wait_window(dlg)
        modo = dlg.resultado
        if not modo:
            return
        caminho = self._caminho_de(iid)
        if modo != "lista":
            destino = ("movidos para a Caixa de Entrada" if modo == "mover"
                       else "excluídos (Itens Excluídos)")
            if not messagebox.askyesno(
                    "Confirmar exclusão no Outlook",
                    f"A pasta “{caminho}” será excluída no Outlook e todos os e-mails dentro dela "
                    f"(e das subpastas) serão {destino}.\n\nContinuar?"):
                return
        del lista[idx]
        self._salvar()
        self._atualizar_arvore()
        if modo != "lista":
            self.tv_res.delete(*self.tv_res.get_children())
            self._travar(True)
            self.bt_parar.config(state="disabled")
            self.var_status.set("Excluindo a pasta no Outlook…")
            threading.Thread(target=excluir_pasta_outlook, daemon=True,
                             args=(self.var_conta.get(), caminho, modo, self.fila)).start()

    # ── arrastar pastas para mudar a hierarquia ───────────────────────────────
    def _arrasto_inicio(self, e):
        linha = self.tv.identify_row(e.y)
        if linha and self.tv.identify_region(e.x, e.y) in ("tree", "cell") \
                and "indicator" not in self.tv.identify_element(e.x, e.y):
            self._arrasto = {"iid": linha, "x": e.x, "y": e.y, "ativo": False, "alvo": None}
        else:
            self._arrasto = None

    def _destacar(self, iid):
        antigo = self._arrasto["alvo"]
        if antigo and self.tv.exists(antigo):
            self.tv.item(antigo, tags=tuple(t for t in self.tv.item(antigo, "tags") if t != "alvo"))
        if iid and self.tv.exists(iid):
            self.tv.item(iid, tags=tuple(self.tv.item(iid, "tags")) + ("alvo",))
        self._arrasto["alvo"] = iid

    def _arrasto_mover(self, e):
        a = self._arrasto
        if not a or self.ocupado:
            return
        if not a["ativo"] and abs(e.x - a["x"]) + abs(e.y - a["y"]) > 8:
            a["ativo"] = True
            self.tv.config(cursor="hand2")
        if a["ativo"]:
            alvo = self.tv.identify_row(e.y) or None
            self._destacar(alvo if alvo != a["iid"] else None)
            return "break"                                  # não deixa o Treeview mudar a seleção

    def _arrasto_fim(self, e):
        a, self._arrasto = self._arrasto, None
        if not a or not a["ativo"]:
            return
        self._arrasto = a
        self._destacar(None)
        self._arrasto = None
        self.tv.config(cursor="")
        self._soltar(a["iid"], self.tv.identify_row(e.y) or None)
        return "break"

    def _soltar(self, origem, alvo):
        """Move a pasta `origem` para dentro de `alvo` (None = nível principal)."""
        if self.ocupado or alvo == origem:
            return
        if alvo and alvo.startswith(origem + "/"):
            self.var_status.set("Uma pasta não pode ser movida para dentro dela mesma.")
            return
        no, lista_origem, idx = self._achar(origem)
        nova_lista = self._achar(alvo)[0]["filhos"] if alvo else self.pastas
        if nova_lista is lista_origem:
            return                                          # já está nesse nível
        if normalizar(no["nome"]) in {normalizar(n["nome"]) for n in nova_lista}:
            messagebox.showwarning("Mover pasta", f"Já existe uma pasta “{no['nome']}” nesse destino.")
            return
        antigo = self._caminho_de(origem)
        pai_novo = self._caminho_de(alvo) if alvo else ""
        novo = f"{pai_novo}/{no['nome']}" if pai_novo else no["nome"]
        resp = messagebox.askyesnocancel(
            "Mover pasta",
            f"Mover “{antigo}” para “{novo}”.\n\n"
            "Sim  →  mover também a pasta (com os e-mails) no Outlook\n"
            "Não  →  mudar só a lista de regras\n"
            "Cancelar  →  não mover")
        if resp is None:
            return
        del lista_origem[idx]
        nova_lista.append(no)
        self._salvar()
        self._atualizar_arvore(self._iid_de(no))
        if resp:
            self.tv_res.delete(*self.tv_res.get_children())
            self._travar(True)
            self.bt_parar.config(state="disabled")
            self.var_status.set("Movendo a pasta no Outlook…")
            threading.Thread(target=mover_pasta_outlook, daemon=True,
                             args=(self.var_conta.get(), antigo, pai_novo, self.fila)).start()
        else:
            self.var_status.set(f"Pasta movida na lista: {novo}")

    def _ler_pastas_outlook(self):
        if self.ocupado:
            return
        self._travar(True)
        self.bt_parar.config(state="disabled")
        self.var_status.set("Lendo as pastas do Outlook…")
        threading.Thread(target=importar_pastas_outlook, daemon=True,
                         args=(self.var_conta.get(), self.fila)).start()

    def _receber_pastas(self, arvore, ignoradas):
        antes = {id(n) for n in self.pastas}
        novas = mesclar_arvore(self.pastas, arvore)
        self._salvar()
        primeira = next((n for n in self.pastas if id(n) not in antes), None)
        self._atualizar_arvore(self._iid_de(primeira) if primeira else None)
        msg = (f"{novas} pasta(s) nova(s) lida(s) do Outlook, ainda sem regra. "
               "Dois cliques numa pasta para adicionar a regra."
               if novas else "Nenhuma pasta nova: a lista já tem todas as pastas do Outlook.")
        if ignoradas:
            msg += f" ({ignoradas} ignorada(s) por ter / \\ : * ? \" < | > no nome.)"
        self.var_status.set(msg)

    def _caminho_de(self, iid):
        """iid '0/1' -> 'Clientes/Pessoa 2' (caminho no Outlook)."""
        nomes, lista = [], self.pastas
        for parte in iid.split("/"):
            no = lista[int(parte)]
            nomes.append(no["nome"])
            lista = no["filhos"]
        return "/".join(nomes)

    def _descendentes(self, no):
        for f in no["filhos"]:
            yield f
            yield from self._descendentes(f)

    def _mover(self, delta):
        iid = self._selecionada()
        if not iid:
            return
        _, lista, idx = self._achar(iid)
        novo = idx + delta
        if not 0 <= novo < len(lista):
            return
        lista[idx], lista[novo] = lista[novo], lista[idx]
        self._salvar()
        prefixo = iid.rsplit("/", 1)[0] + "/" if "/" in iid else ""
        self._atualizar_arvore(f"{prefixo}{novo}")

    def _duplo_clique(self, e):
        if self.tv.identify_region(e.x, e.y) == "heading":
            return
        linha = self.tv.identify_row(e.y)
        if linha:
            self.tv.selection_set(linha)
            self._editar()
        else:
            self._nova()
        return "break"                      # evita recolher/expandir a pasta no duplo clique

    def _menu_contexto(self, e):
        linha = self.tv.identify_row(e.y)
        if linha:
            self.tv.selection_set(linha)
        com = "normal" if linha else "disabled"
        for i in (0, 1, 4, 5, 7):
            self.menu.entryconfig(i, state=com)
        self.menu.tk_popup(e.x_root, e.y_root)

    def _importar(self):
        win = tk.Toplevel(self.root)
        win.title("Colar várias linhas")
        win.transient(self.root)
        win.geometry("660x340")
        ttk.Label(win, padding=8, text="Uma regra por linha, no formato:\n"
                  "    Maria - REGRA: Maria da Silva Souza or 38292839\n"
                  "    Clientes/Pessoa 1 - REGRA: Fulano de Tal or 111.222.333-44").pack(anchor="w")
        txt = tk.Text(win, height=10)
        txt.pack(fill="both", expand=True, padx=8)

        def aplicar():
            validas, ruins = [], []
            for linha in txt.get("1.0", "end").splitlines():
                if not linha.strip():
                    continue
                m = LINHA_REGRA.match(linha)
                if m and not validar_regra(m["pasta"], m["regra"]):
                    validas.append((caminho_pasta(m["pasta"]), m["regra"].strip()))
                else:
                    ruins.append(linha.strip())
            if ruins:
                messagebox.showwarning("Linhas ignoradas",
                                       "Formato não reconhecido:\n\n" + "\n".join(ruins), parent=win)
            ultimo = None
            for caminho, regra in validas:
                ultimo = inserir_caminho(self.pastas, caminho, regra)
            if ultimo:
                self._salvar()
                self._atualizar_arvore(self._iid_de(ultimo))
            if validas or not ruins:
                win.destroy()

        ttk.Button(win, text="Adicionar", command=aplicar).pack(pady=8)

    # ── execução ──────────────────────────────────────────────────────────────
    def _listar_contas(self):
        self.var_status.set("Lendo as contas do Outlook…")
        threading.Thread(target=self._carregar_contas, daemon=True).start()

    def _carregar_contas(self):
        try:
            self.fila.put(("contas", listar_contas()))
        except Exception as e:
            self.fila.put(("erro", explicar_erro(e)))

    def _iniciar(self, mover: bool):
        if self.ocupado:
            return
        regras = achatar(self.pastas)
        if not regras:
            messagebox.showwarning("Sem regras", "Cadastre ao menos uma pasta com regra.")
            return
        campos = [k for k in CAMPOS if self.var_campos[k].get()]
        compiladas = compilar_regras(regras)
        usa_padrao = any(c is None for _, grupos in compiladas for _, pos, neg in grupos
                         for _, c in pos + neg)              # algum termo sem prefixo de campo
        if usa_padrao and not campos:
            messagebox.showwarning("Onde procurar", "Marque ao menos um campo.")
            return
        if mover and not messagebox.askyesno(
                "Organizar",
                "Mover para as pastas os e-mails da Caixa de Entrada que casarem com as regras?\n\n"
                "Pastas que não existirem serão criadas dentro da Caixa de Entrada.\n"
                "Nenhum e-mail é apagado, e dá para desfazer depois."):
            return

        self.tv_res.delete(*self.tv_res.get_children())
        self.parar.clear()
        self._t0 = time.time()
        self._travar(True)
        self.var_status.set("Analisando…")
        self._salvar()
        threading.Thread(
            target=processar, daemon=True,
            args=(self.var_conta.get(), compiladas, campos, mover, self.fila, self.parar,
                  PERIODOS.get(self.var_periodo.get(), 0))).start()

    def _travar(self, ocupado: bool):
        self.ocupado = ocupado
        for bt in (self.bt_simular, self.bt_mover):
            bt.config(state="disabled" if ocupado else "normal")
        self.bt_parar.config(state="normal" if ocupado else "disabled")
        if not ocupado:
            self.barra["value"] = 0
        self._atualizar_desfazer()

    def _atualizar_desfazer(self):
        historico = carregar_historico()
        if historico:
            ultima = historico[-1]
            self.bt_desfazer.config(
                text=f"↩ Desfazer última organização ({len(ultima['itens'])} e-mails, {ultima['quando']})")
        else:
            self.bt_desfazer.config(text="↩ Desfazer última organização")
        self.bt_desfazer.config(state="normal" if historico and not self.ocupado else "disabled")

    def _desfazer(self):
        historico = carregar_historico()
        if self.ocupado or not historico:
            return
        ultima = historico[-1]
        if not messagebox.askyesno(
                "Desfazer organização",
                f"Devolver para a Caixa de Entrada os {len(ultima['itens'])} e-mails movidos em "
                f"{ultima['quando']}?\n\nE-mails que você já apagou ou moveu depois não serão "
                "encontrados. As pastas criadas continuam no Outlook (vazias)."):
            return
        self.tv_res.delete(*self.tv_res.get_children())
        self._desfazendo = True
        self._travar(True)
        self.bt_parar.config(state="disabled")
        self.var_status.set("Desfazendo…")
        threading.Thread(target=desfazer, daemon=True,
                         args=(ultima["conta"], ultima["itens"], self.fila)).start()

    def _poll(self):
        try:
            while True:
                tipo, *dados = self.fila.get_nowait()
                if tipo == "contas":
                    contas = dados[0]
                    self.cb_conta["values"] = [CONTA_PADRAO] + contas
                    if self.var_conta.get() not in [CONTA_PADRAO] + contas:
                        self.var_conta.set(CONTA_PADRAO)
                    self.var_status.set(f"{len(contas)} conta(s) encontrada(s).")
                elif tipo == "prog":
                    self.barra["maximum"] = max(dados[1], 1)
                    self.barra["value"] = dados[0]
                elif tipo == "achado":
                    self.tv_res.insert("", "end", values=dados[0])
                elif tipo == "fim":
                    dur = time.time() - getattr(self, "_t0", time.time())
                    sufixo = "⏹ Cancelado" if self.parar.is_set() else "✅ Concluído"
                    self.var_status.set(f"{dados[0]}  {sufixo} em {dur:.0f}s")
                    self._travar(False)
                elif tipo == "pastas_outlook":
                    self._receber_pastas(*dados)
                    self._travar(False)
                elif tipo == "removida":
                    self.var_status.set(dados[0])
                    self._travar(False)
                elif tipo == "historico":
                    self._atualizar_desfazer()
                elif tipo == "desfeito":                # a organização desfeita sai do histórico
                    historico = carregar_historico()
                    if historico:
                        salvar_historico(historico[:-1])
                    self._desfazendo = False
                    self.var_status.set(dados[0])
                    self._travar(False)
                elif tipo == "erro":
                    self.var_status.set("Erro.")
                    self._desfazendo = False
                    self._travar(False)
                    messagebox.showerror("Outlook", dados[0])
        except queue.Empty:
            pass
        self.root.after(100, self._poll)


def main():
    Tema.tornar_dpi_consciente()
    root = tk.Tk()
    app = App(root)
    try:
        root.state("zoomed")                    # abre em tela cheia, como a Central
    except Exception:
        pass
    root.mainloop()


if __name__ == "__main__":
    main()
