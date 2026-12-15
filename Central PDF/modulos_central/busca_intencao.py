# -*- coding: utf-8 -*-
"""Busca por descrição ("o que você quer fazer") — 100% offline, sem internet e sem enviar nada para fora.

A pessoa escreve uma frase comum ("quero diminuir o pdf para mandar no tribunal") e a busca devolve as ferramentas
(e a sub-aba) que melhor combinam, com o motivo. Como funciona:
  • cada ferramenta tem FRASES DE EXEMPLO em português do dia a dia (CATALOGO);
  • a frase digitada é limpa (sem acento, sem "quero/preciso/como…") e comparada palavra a palavra com as frases e
    palavras-chave de cada ferramenta, aceitando sinônimos (diminuir = reduzir = comprimir) e erros de digitação;
  • palavras raras (ex.: "tribunal", "ocr") pesam mais que as comuns (ex.: "pdf", "arquivo").
Para ensinar uma frase nova, basta acrescentá-la na ferramenta certa do CATALOGO.
"""
import difflib
import math
import re
import unicodedata

# (chave do menu, índice da sub-aba ou None, frases de exemplo, palavras-chave)
CATALOGO = [
    # ── Editar PDF (visual): um grupo de frases por tipo de tarefa ──
    ("aba8", None,
     ["remover páginas do pdf", "apagar uma página", "tirar páginas que não quero", "tirar páginas em branco do pdf",
      "deletar páginas", "tem página sobrando no meio do documento quero eliminar", "girar páginas", "rotacionar",
      "virar página de cabeça para baixo", "página está de lado", "o scanner virou uma página de ponta cabeça",
      "mudar a ordem das páginas", "reordenar páginas arrastando", "quero reorganizar as páginas", "trocar páginas de lugar",
      "duplicar uma página", "repetir página várias vezes", "copiar a mesma página 5 vezes", "adicionar página em branco",
      "página extra no fim", "página em branco depois de cada ímpar para imprimir frente e verso",
      "extrair algumas páginas", "salvar só algumas páginas", "quero pegar só da página 5 até a 9 e salvar", "ver miniaturas das páginas"],
     "pagina paginas remover apagar girar reordenar duplicar branca extrair miniatura editar editor visual organizar"),
    ("aba8", None,
     ["inserir páginas de outro pdf", "colocar uma página dentro de outro pdf", "substituir uma página por outra",
      "trocar uma página de um pdf por outra de outro pdf", "trocar a página 3 por outra", "incluir uma página no meio do documento",
      "incluir a procuração no meio do contrato", "colocar um anexo no meio do pdf"],
     "inserir substituir outro pdf doador incluir anexo meio"),
    ("aba8", None,
     ["dividir o pdf em partes", "cortar o pdf em pedaços", "separar o pdf em vários arquivos", "dividir por tamanho em mb",
      "fatiar o processo em volumes", "dividir o processo em volumes", "cortar o pdf depois de determinada página"],
     "dividir cortar partes pedacos separar volumes fatiar mb"),
    ("aba8", None,
     ["comprimir o pdf", "diminuir o tamanho do pdf", "encolher o pdf", "deixar o pdf mais leve"],
     "comprimir diminuir tamanho leve compressao reduzir"),
    ("aba8", None,
     ["escrever no pdf", "escrever um texto em todas as páginas", "colocar carimbo", "colocar carimbo de aprovado", "assinar o documento",
      "colocar assinatura escaneada", "anotar no pdf", "rubricar as páginas", "colocar meu nome e a data no rodapé de cada página",
      "sobrepor texto", "escrever o nome e a data no rodapé", "ocultar dados no pdf que estou editando"],
     "escrever texto carimbo assinar assinatura anotar rubricar rodape cabecalho sobrepor"),
    # ── Juntar ──
    ("aba2", 0,
     ["juntar vários pdfs em um só", "unir pdfs", "mesclar arquivos pdf", "combinar documentos em um único pdf",
      "juntar todos os pdfs da pasta", "unificar arquivos", "fundir documentos", "anexar um pdf no final do outro",
      "colocar um pdf depois do outro", "montar um pdf único com vários", "somar os pdfs numa peça só"],
     "juntar unir unificar mesclar combinar merge fundir anexar pdfs pasta unico sequencia"),
    ("aba2", 1,
     ["intercalar páginas de dois pdfs", "juntar frente e verso", "misturar páginas pares e ímpares",
      "digitalizei a frente e o verso em arquivos separados", "alternar páginas do arquivo a com o b", "escaneei os dois lados separadamente e quero montar na ordem certa", "frente num arquivo e verso em outro"],
     "intercalar intercalado alternar misturar frente verso pares impares"),
    # ── Preparar para protocolo ──
    ("aba24", 0,
     ["numerar as páginas do pdf", "colocar número de folha", "numerar folhas fls", "paginar o processo",
      "numeração de páginas para petição", "colocar numeração bates"],
     "numerar numeracao folhas fls paginar paginas numero processo peticao bates"),
    ("aba24", 1,
     ["diminuir o pdf para mandar no tribunal", "pdf muito grande para o protocolo", "limite de mb do peticionamento",
      "reduzir o tamanho do arquivo", "quero deixar o arquivo mais leve", "pdf gigante não sobe no sistema", "dividir em partes de 10 mb", "o tribunal não aceita arquivo tão grande",
      "comprimir pdf para enviar", "arquivo pesado demais", "o arquivo ficou com 40 megas e preciso diminuir",
      "o sistema do tribunal rejeitou o arquivo por causa do peso", "preciso cortar o pdf em arquivos menores para caber no limite"],
     "reduzir comprimir diminuir tamanho peso mb dividir tribunal protocolo peticionamento limite upload"),
    ("aba24", 2,
     ["tornar o pdf pesquisável", "fazer ocr no pdf escaneado", "copiar texto de um pdf escaneado",
      "pesquisar palavra num documento escaneado", "reconhecer o texto das páginas", "fazer ocr", "aplicar ocr no pdf", "ocr",
      "não consigo selecionar o texto do pdf", "o pdf é uma imagem e não deixa copiar o texto"],
     "ocr pesquisavel pesquisar texto escaneado reconhecer copiar"),
    ("aba24", 3,
     ["página escaneada torta", "página escaneada de lado", "pdf escaneado de cabeça para baixo",
      "corrigir a orientação das páginas automaticamente", "endireitar páginas inclinadas"],
     "endireitar torta inclinada orientacao girar escaneado automatico"),
    ("aba24", 4,
     ["duas páginas por folha", "imprimir quatro páginas por folha", "mudar de a3 para a4", "ajustar o tamanho da folha",
      "juntar várias páginas numa folha só", "mais de uma página na mesma folha", "dois slides por página", "reduzir o consumo de papel na impressão"],
     "paginas por folha a4 a3 layout imprimir tamanho ajustar"),
    ("aba24", 8,
     ["não deixar ninguém editar o pdf", "mandar o pdf para a pessoa só ver e não alterar", "dificultar a edição do pdf",
      "transformar o pdf em imagem", "achatar o pdf em imagens", "deixar o pdf só com imagens sem texto", "blindar o pdf",
      "proteger o pdf contra alteração", "impedir que copiem o texto do pdf", "travar o pdf para não editar", "pdf que não dá para editar"],
     "blindar blindado achatar imagem imagens proteger bloquear travar editar alterar copiar texto somente leitura senha cifrar"),
    # ── Tarjar ──
    ("aba15", None,
     ["esconder o cpf", "ocultar dados pessoais", "tarjar o nome", "cobrir valores em dinheiro", "censurar informações do documento",
      "proteger dados sensíveis lgpd", "apagar telefone e e-mail do pdf", "esconder o nome da mãe", "tarja preta nos valores",
      "ocultar número do rg", "esconder data de nascimento", "esconder dados do cliente antes de enviar", "riscar os números de documento",
      "riscar informações confidenciais", "deixar o documento anônimo"],
     "ocultar esconder tarjar tarja censurar cobrir sigilo sensivel lgpd cpf rg nome mae nit cnpj telefone email valores dinheiro"),
    # ── Automatizar ──
    ("aba31", None,
     ["aplicar o mesmo tratamento em vários pdfs", "processar uma pasta inteira de uma vez", "fazer tudo em lote",
      "automatizar uma sequência de passos", "criar uma receita", "repetir o mesmo processo em todos os arquivos", "passar a mesma configuração em dezenas de arquivos", "centenas de pdfs de uma vez",
      "fazer em todos os arquivos da pasta", "fazer o mesmo ajuste em toda a pasta de clientes"],
     "automatizar lote receita receitas varios pasta inteira todos sequencia passos repetir"),
    # ── Converter ──
    ("aba23", 0,
     ["transformar foto em pdf", "converter imagem em pdf", "jpg para pdf", "png para pdf", "converter word em pdf",
      "word para pdf", "excel para pdf", "transformar planilha em pdf", "fotos do celular em um único pdf", "fotos de documentos em um arquivo pdf",
      "digitalizar com a câmera", "documento do word virar pdf", "imagem em pdf", "tabela do excel em pdf", "planilha em pdf"],
     "converter transformar imagem foto jpg png word docx excel xlsx planilha pdf celular camera"),
    ("aba23", 1,
     ["converter pdf para word", "pdf para docx", "transformar pdf em excel", "pdf para planilha", "converter pdf em imagem",
      "pdf para jpg", "pdf para png", "extrair o texto do pdf", "pdf para txt", "salvar o pdf em outro formato", "editar texto do pdf no word", "pdf virar word editável", "tirar o texto do pdf",
      "pdf em fotos", "pdf em planilha", "extrair as imagens das páginas", "salvar cada página como imagem"],
     "converter pdf word docx excel xlsx imagem jpg png texto txt extrair exportar formato"),
    # ── Buscar ──
    ("aba11", 0,
     ["procurar um nome no pdf", "achar a página que tem determinado nome", "localizar um texto dentro do pdf",
      "extrair as páginas que contêm uma palavra", "buscar uma pessoa nos documentos", "em que página está esse cliente", "encontrar páginas com o nome do réu", "onde aparece o nome de uma pessoa nos documentos",
      "separar as páginas que citam determinada pessoa"],
     "buscar procurar achar localizar nome texto pagina extrair pessoa cliente palavra"),
    ("aba11", 1,
     ["pesquisar uma palavra em todos os meus pdfs", "buscar em todas as pastas de uma vez", "em quais documentos aparece essa palavra",
      "criar um índice dos meus pdfs", "pesquisa rápida em milhares de arquivos", "achar em qual processo aparece o nome", "procurar um termo em vários pdfs ao mesmo tempo",
      "achar o contrato que fala de determinada cláusula", "pesquisar no acervo inteiro",
      "buscar por significado", "pesquisar pelo assunto e não pela palavra exata", "achar documentos parecidos com o que eu descrever",
      "busca inteligente nos meus pdfs", "procurar um documento descrevendo o que ele trata", "pesquisa semântica"],
     "indice indexar indexada pesquisa rapida todos pdfs pastas acervo palavra termo achar varios significado semantica semantico assunto "
     "parecido semelhante sinonimo inteligente ia descrever tema"),
    # ── Formulários / Comparar ──
    ("aba60", 0,
     ["preencher um formulário em pdf", "preencher vários formulários com uma planilha", "gerar um pdf por pessoa a partir de um modelo",
      "mala direta em pdf", "preencher os campos de um pdf", "formulário com os dados de cada colaborador", "fazer vários documentos iguais com dados diferentes"],
     "formulario preencher campos planilha modelo lote mala direta dados colaborador"),
    ("aba60", 1,
     ["achatar o formulário", "travar os campos preenchidos", "não deixar editar o pdf preenchido", "fazer os comentários virarem parte da página",
      "tirar a possibilidade de editar os campos"],
     "achatar travar flatten campos formulario comentarios editar bloquear"),
    ("aba62", None,
     ["comparar duas versões de um contrato", "ver o que mudou entre dois pdfs", "achar as diferenças entre dois documentos", "comparar a minuta com a versão final",
      "o que foi alterado no contrato", "conferir se mudaram alguma cláusula", "diferença entre duas versões do documento",
      "comparar dois arquivos word", "comparar duas planilhas do excel", "ver o que mudou entre duas planilhas", "comparar o word com o pdf assinado",
      "o que mudou na planilha", "comparar a minuta em word com o pdf", "diferença entre duas versões em docx", "conferir se alguém mexeu nos valores da planilha"],
     "comparar diferenca versao versoes contrato mudou alterado minuta antes depois clausula word docx excel xlsx planilha planilhas celula formula"),
    # ── Bloquear (senha) ──
    ("aba80", 0,
     ["colocar senha no pdf", "proteger o arquivo com senha", "bloquear o pdf para não editar", "impedir que copiem o texto do pdf",
      "colocar senha no word", "colocar senha na planilha do excel", "não deixar editar o documento", "deixar o arquivo somente leitura",
      "criptografar um arquivo", "proteger o contrato antes de mandar para o cliente", "travar a planilha para ninguém mexer",
      "senha para abrir o documento", "bloquear a impressão do pdf", "trancar o arquivo", "proteger o documento contra alterações",
      "colocar a marca d'água do escritório no documento", "pôr o logo do escritório no fundo das páginas"],
     "bloquear bloqueio proteger protecao senha criptografar cifrar travar trancar cadeado somente leitura editar copiar imprimir pdf word docx excel xlsx planilha abrir marca dagua logo escritorio"),
    ("aba80", 1,
     ["tirar a senha do pdf", "remover a senha do word", "desbloquear um arquivo", "liberar a edição do documento",
      "abrir um arquivo protegido e tirar a senha", "tirar a proteção da planilha", "o pdf está travado e eu sei a senha"],
     "desbloquear tirar remover liberar senha protecao proteger pdf word excel travado"),
    # ── Renomear ──
    ("aba3", 0,
     ["renomear arquivos pelo nome que está dentro do documento", "ler o código no documento e renomear",
      "dar nome aos arquivos usando ocr", "separar pdf por pessoa e nomear", "identificar de quem é cada página e nomear", "dar nome nos arquivos conforme o conteúdo", "padronizar os nomes lendo o conteúdo do documento",
      "os arquivos estão com nomes bagunçados", "organizar os nomes dos arquivos", "mudar o nome de vários arquivos de uma vez"],
     "renomear nomear conteudo ocr codigo identificar planilha pessoa separar"),
    ("aba3", 1,
     ["corrigir nomes de arquivos já separados", "arrumar os nomes dos pdfs", "consertar nomes errados"],
     "corrigir consertar arrumar nomes ajustar separados"),
    ("aba3", 2,
     ["adicionar sufixo ao nome do arquivo", "acrescentar rg cpf no final do nome", "colocar o tipo do documento no nome",
      "nomear arquivos de uma pessoa em ordem"],
     "sufixo sufixos acrescentar adicionar tipo documento descricao ordem nome rg cpf"),
    ("aba3", 3,
     ["trocar só o final do nome dos arquivos", "mudar o sufixo de vários arquivos", "trocar diversos por cartão de ponto"],
     "trocar mudar sufixo terminacao final nome varios arquivos"),
    # ── Listar ──
    ("aba20", 0,
     ["listar os códigos que aparecem nos nomes dos arquivos", "lista de nomes das pastas", "listar sem repetir"],
     "listar lista codigos nomes arquivos sem repetir txt"),
    ("aba20", 1,
     ["quantas pessoas tem no pdf", "contar as pessoas de um pdf", "listar os nomes que aparecem dentro do pdf",
      "ler o pdf e listar os códigos", "número de pessoas no pdf", "quantos clientes diferentes tem nesse pdf grande"],
     "contar quantos quantas pessoas listar nomes codigos ler pdf conteudo"),
    # ── Classificar (aprendizado local) ──
    ("aba70", 0,
     ["descobrir que tipo de documento é cada pdf", "classificar os documentos por tipo", "separar atestados de laudos e contratos",
      "reconhecer o tipo do documento sozinho", "sugerir o tipo de cada arquivo", "organizar uma pilha de documentos de vários tipos",
      "saber quem emitiu o documento", "nomear os arquivos com o tipo do documento", "pôr cada documento na pasta do seu tipo"],
     "classificar tipo documento atestado laudo contrato recibo emissor separar organizar triagem reconhecer sugerir"),
    ("aba70", 1,
     ["ensinar o programa a reconhecer meus documentos", "treinar com pastas já organizadas", "o programa aprender com os arquivos que já separei",
      "aprender com os nomes dos arquivos", "treinar o classificador"],
     "treinar ensinar aprender aprendizado pasta organizada exemplos memoria"),
    ("aba70", 2,
     ["ver o que o programa aprendeu", "quanto o programa acerta", "apagar o que o programa aprendeu", "levar o aprendizado para outro computador"],
     "memoria aprendido acerto exportar importar esquecer emissores"),
    # ── Criar pastas ──
    ("aba40", None,
     ["criar a pasta de um colaborador novo", "criar pastas com as subpastas padrão", "criar a pasta de uma pessoa nova com Benefícios e Contrato",
      "cadastrar um funcionário novo e criar a pasta dele", "criar a estrutura de pastas de um PJ", "montar as subpastas de uma pessoa"],
     "criar pasta pastas nova novo colaborador funcionario pessoa subpastas estrutura modelo regra cadastrar admissao"),
    # ── Enviar ──
    ("aba5", None,
     ["enviar arquivos para a pasta da pessoa", "organizar os arquivos nas pastas", "guardar na pasta do cliente",
      "mover os documentos para as pastas certas", "criar a pasta de uma pessoa nova", "arquivar documentos na rede",
      "separar documentos por pessoa e guardar", "colocar cada documento na pasta do respectivo cliente", "cadastrar uma pasta nova para um cliente"],
     "enviar pasta pastas mover copiar guardar arquivar organizar cliente pessoa rede subpasta criar nova"),
    # ── IA ──
    ("aba90", None,
     ["usar a inteligência artificial", "onde o programa usa IA", "instalar a IA", "remover a IA para liberar espaço",
      "ver o que a inteligência artificial faz", "a IA está instalada"],
     "ia inteligencia artificial assistente modelo instalar baixar remover gerenciar"),
]

# Palavras que não ajudam a achar a ferramenta
STOPWORDS = set("""
a o as os um uma uns umas de do da dos das em no na nos nas num numa por para pra pro com sem sobre ate ao aos
e ou que se como quando onde qual quais quero queria quer gostaria preciso precisava precisa precisamos
fazer faco fazendo posso pode podemos poderia ser estar tem tenho temos ter tinha ha eu me meu minha meus minhas
seu sua seus suas nosso nossa isso isto esse essa esses essas este esta estes estas aquele aquela aqui ali la
mais menos muito muita muitos muitas pouco tudo todo toda todos todas cada vez ja ainda so apenas favor ajuda ajudar
uso usar usando quero vou vai ir dar algum alguma alguns algumas qualquer coisa jeito forma maneira
pdf pdfs arquivo arquivos documento documentos
""".split())

# Sinônimos do dia a dia: palavras do mesmo grupo valem (quase) o mesmo
SINONIMOS = [
    "diminuir reduzir comprimir encolher compactar leve pesado pesada peso tamanho grande",
    "dividir separar cortar fatiar partir segmentar quebrar picotar pedacos partes volumes",
    "juntar unir mesclar combinar agrupar unificar fundir somar misturar",
    "remover apagar excluir deletar tirar eliminar descartar",
    "girar rotacionar inverter rodar",
    "converter transformar exportar passar salvar virar",
    "esconder ocultar tarjar cobrir censurar proteger tarja riscar anonimizar confidencial sigilo",
    "renomear nomear",
    "trocar mudar substituir alterar",
    "inserir incluir colocar encaixar adicionar acrescentar botar enfiar anexar",
    "mb mega megas megabyte megabytes",
    "caber limite maximo",
    "foto imagem figura jpg jpeg png camera celular",
    "branco vazio vazia",
    "escaneado digitalizado scan scaneado escaner",
    "tribunal protocolo peticionamento justica pje esaj processo rejeitou rejeitar recusou",
    "numerar numeracao paginar folha folhas fls",
    "enviar mandar mover guardar arquivar organizar",
    "buscar procurar achar localizar encontrar pesquisar",
    "listar lista relacao",
    "contar quantos quantas quantidade",
    "pasta diretorio",
    "pessoa pessoas cliente clientes colaborador funcionario",
    "nome nomes",
    "codigo matricula registro re",
]


def _sem_acento(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", str(t)) if unicodedata.category(c) != "Mn")


_SUFIXOS = ("amentos", "amento", "acoes", "acao", "ando", "endo", "indo", "adas", "adas", "idas", "idos", "ados",
            "ada", "ido", "ida", "ado", "ores", "ador", "ais", "ar", "er", "ir", "am", "em", "es", "s", "r")


def _raiz(p: str) -> str:
    for suf in _SUFIXOS:
        if p.endswith(suf) and len(p) - len(suf) >= 4:
            return p[: -len(suf)]
    return p


def _direcao(t: str) -> list:
    """"foto PARA pdf" (entra em PDF) x "pdf PARA word" (sai do PDF): as palavras pdf/para somem como stopwords,
    então a direção vira uma palavra própria."""
    extra = []
    if re.search(r"\b(para|pra|em|a|no|num|ao|virar|vira|virando|vire)\s+(um\s+|o\s+)?(arquivo\s+|documento\s+)?pdfs?\b", t):
        extra.append("zzparapdf")
    if re.search(r"\bpdfs?\s+(para|pra|em|a|como|no|num|virar|vira|virando)\b", t) or re.search(r"\b(do|de|dos|dum)\s+pdfs?\b", t):
        extra.append("zzdepdf")
    return extra


def _tokens(texto: str, tirar_stopwords: bool = True) -> list:
    t = _sem_acento(texto).lower()
    palavras = re.findall(r"[a-z]+|\d+", t)
    saida = []
    for p in palavras:
        if p.isdigit():
            continue
        if tirar_stopwords and p in STOPWORDS:
            continue
        if len(p) < 2:
            continue
        saida.append(_raiz(p))
    if tirar_stopwords:
        saida += _direcao(t)
    return saida


_GRUPO = {}
for _i, _g in enumerate(SINONIMOS):
    for _p in _g.split():
        _GRUPO.setdefault(_raiz(_p), _i)


def _casa(q: str, v: str) -> float:
    """Quão bem a palavra digitada `q` casa com a palavra `v` do catálogo (raízes já calculadas)."""
    if q == v:
        return 1.0
    if len(q) >= 4 and len(v) >= 4 and (v.startswith(q) or q.startswith(v)):
        return 0.9
    g = _GRUPO.get(q)
    if g is not None and g == _GRUPO.get(v):
        return 0.8
    if len(q) >= 5 and len(v) >= 5 and abs(len(q) - len(v)) <= 1:              # erro de digitação
        if difflib.SequenceMatcher(None, q, v).ratio() >= 0.84:
            return 0.7
    return 0.0


class _Alvo:
    def __init__(self, chave, sub, frases, palavras):
        self.chave, self.sub = chave, sub
        self.frases = [(f, _tokens(f)) for f in frases]
        self.vocab = set(_tokens(palavras))
        for _f, tk in self.frases:
            self.vocab.update(tk)


_ALVOS = [_Alvo(*item) for item in CATALOGO]
_DF = {}
for _a in _ALVOS:
    for _v in _a.vocab:
        _DF[_v] = _DF.get(_v, 0) + 1
_TODAS = set(_DF)
_N = len(_ALVOS)


def _peso(token: str) -> float:
    """Palavra rara no catálogo pesa mais (tribunal, ocr, cpf); palavra que está em tudo pesa pouco."""
    df = _DF.get(token)
    if df is None:                                                              # palavra desconhecida: tenta pelos sinônimos
        grupo = _GRUPO.get(token)
        if grupo is None:
            return 0.0
        df = max(1, min((_DF.get(v, _N) for v, g in _GRUPO.items() if g == grupo), default=_N))
    return math.log(1.0 + _N / df)


def _melhor(token: str, vocab) -> float:
    return max((_casa(token, v) for v in vocab), default=0.0)


def buscar(consulta: str, maximo: int = 4) -> list:
    """→ [{"chave", "sub", "pontos", "motivo"}] ordenado do melhor para o pior (vazio se nada combina)."""
    q = _tokens(consulta)
    q = [t for t in q if _peso(t) > 0]
    if not q:
        return []
    pesos = {t: _peso(t) for t in q}
    soma_pesos = sum(pesos.values())
    resultados = []
    for a in _ALVOS:
        # 1) cobertura: quanto do que a pessoa disse aparece nessa ferramenta
        cobertura = sum(pesos[t] * _melhor(t, a.vocab) for t in q) / soma_pesos
        # 2) melhor frase de exemplo (dice ponderado)
        melhor_frase, melhor_nota = "", 0.0
        for frase, tk in a.frases:
            if not tk:
                continue
            inter = sum(pesos[t] * _melhor(t, tk) for t in q)
            tam_f = sum(_peso(v) for v in tk) or 1.0
            nota = 2 * inter / (soma_pesos + tam_f)
            if nota > melhor_nota:
                melhor_nota, melhor_frase = nota, frase
        pontos = 0.5 * cobertura + 0.5 * melhor_nota
        if pontos > 0.10:
            resultados.append({"chave": a.chave, "sub": a.sub, "pontos": pontos, "motivo": melhor_frase})
    resultados.sort(key=lambda r: -r["pontos"])
    vistos, unicos = set(), []
    for r in resultados:                                                         # (ferramenta, sub-aba) aparece uma vez só
        if (r["chave"], r["sub"]) not in vistos:
            vistos.add((r["chave"], r["sub"]))
            unicos.append(r)
    resultados = unicos
    if resultados:
        corte = resultados[0]["pontos"] * 0.55                                  # esconde o que é bem pior que o melhor
        resultados = [r for r in resultados if r["pontos"] >= corte]
    # no máximo uma sub-aba por ferramenta quando a diferença é pequena não é necessário: o app mostra todas
    return resultados[:maximo]
