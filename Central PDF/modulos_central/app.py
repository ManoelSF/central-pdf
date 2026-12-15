# -*- coding: utf-8 -*-
"""Janela principal (CentralPDFApp), menu lateral, busca inteligente e ajustes de arrastar-e-soltar."""
import os
import re
import io
import json
import shutil
import unicodedata
import threading
import concurrent.futures
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext, simpledialog
from pathlib import Path
from PIL import Image, ImageTk
import difflib
import bisect
import fitz
import pytesseract
import pandas as pd
from pytesseract import Output as _TessOutput
import pymupdf
from modulos_central.conteudo import (
    AbaImagensParaPDF, AbaOcultarValores)
from modulos_central.nucleo import (
    NOME_PROGRAMA, PASTA_PROGRAMA, VERSAO, caminhos, cpdf_logs, cpdf_versao,
    AbaGrupo, CONFIG_FILE, COR_ACENTO_ESC, COR_FUNDO,
    COR_NAV, COR_NAV_ATIVO, COR_NAV_HOVER, COR_NAV_TEXTO,
    COR_NAV_TITULO, COR_TEXTO, COR_TEXTO_SUAVE, DND_FILES,
    FONTE, MesaVisual, TEM_DND, TEM_DROP_NATIVO, drop_nativo, _TkBase,
    aplicar_icone, aplicar_tema, criar_planilha_vazia, definir_app_id,
    normalizar_texto, semear_config)
from cadastro_ui import criar_novo as criar_cadastro_novo, dialogo_cadastro
import visual_central as vc
from tema_central import (
    PALETA, COR_TEXTO_SUAVE,
    Fluxo, dialogo_tutorial, tutorial_automatico, ZOOMS, zoom_usuario, zoom_vizinho, mudar_zoom_e_reiniciar, esc, rolagem_da_roda, caber, tam_janela, COR_AJUDA_BG, COR_AJUDA_BORDA, COR_AVISO, COR_ERRO, COR_NAV_ATIVO_TXT, COR_NAV_BUSCA, COR_NAV_BUSCA_BORDA,
    COR_NAV_BUSCA_TXT, COR_NAV_MARCA, COR_NAV_SUB_ATIVO, COR_OK, dialogo_visual)
from modulos_central.busca_intencao import buscar as buscar_intencao
from modulos_central.exportar import AbaPDFParaOutros
from modulos_central.paginas import AbaIntercalarPDFs, AbaJuntar
from modulos_central.criar_pastas import AbaCriarPastas
from modulos_central.digitalizacao import AbaSepararQR, AbaLimparScans, AbaPastaVigiada, AbaRenomearTitulo
from modulos_central.destinos import AbaEnviarPastas
from modulos_central.analise_ui import AbaIndice, AbaComparar, AbaPreencherForm, AbaAchatar
from modulos_central.paleta import Paleta
from modulos_central.protecao_ui import AbaBloquear, AbaDesbloquear
from modulos_central.aprendizado_ui import AbaClassificar, AbaTreinar, AbaMemoria
from modulos_central.protocolo import (
    AbaBates, AbaCarimbo, AbaHigienizar, AbaEndireitarGirar, AbaLayoutFolha, AbaNumerarFolhas, AbaOcrPesquisavel, AbaReduzirDividir)
from modulos_central.receitas import AbaReceitas
from modulos_central.blindar_ui import AbaBlindar
from modulos_central.ia_painel import AbaIA
from modulos_central.renomear import (
    AbaBuscarNomePaginas, AbaListarREs, AbaREsDoPDF, AbaRenomearCorrige, AbaRenomearRE,
    AbaRenomeia, AbaTrocarSufixo)

# ──────────────────────────────────────────────────────────────────────────────
#  BUSCA INTELIGENTE DO MENU
#  Palavras-chave por ferramenta + grupos de sinônimos (dividir ≈ separar ≈ cortar…)
# ──────────────────────────────────────────────────────────────────────────────
PALAVRAS_CHAVE = {
    "aba8":  ("editar organizar paginas remover excluir apagar eliminar tirar texto filtrar limpar numero escolher miniatura branco manter extrair ultima capa "
              "reordenar ordenar ordem mover arrastar trocar inserir incluir colocar encaixar adicionar acrescentar duplicar repetir copiar multiplicar girar rotacionar virar "
              "inverter cabeca baixo 180 pagina branca vazia impar par impressao substituir posicao "
              "dividir divisor separar cortar fatiar partir recortar partes intervalo tamanhos pdf grande split segmentar comprimir reduzir mb anotar carimbo assinatura"),
    "aba2":  "juntar unir unificar mesclar combinar merge pdfs pasta um unico arquivo sequencia indice sumario marcadores bookmarks fls intercalar intercalado alternar misturar frente verso paginas pares impares",
    "aba24": "numerar numeracao folhas fls paginas protocolo tribunal processo peticao reduzir comprimir diminuir tamanho mb dividir ocr pesquisavel pesquisar texto endireitar torta inclinada girar orientacao automatico duas paginas por folha a4 a3 ajustar layout bates carimbo preparar marca dagua timbre papel timbrado higienizar sanitizar metadados autor comentarios anexos javascript limpar identificador blindar blindado achatar imagem imagens proteger travar bloquear editar alterar somente leitura",
    "aba15": "ocultar esconder tarja tarjar censurar redigir grifar valores dinheiro monetario salario sigilo sensivel dados lgpd cpf rg nome remover excluir apagar texto",
    "aba31": "receita receitas lote batch automatizar automatico sequencia passos varios pdfs pasta todos aplicar repetir modelo numerar reduzir dividir remover brancas girar carimbo",
    "aba23": "converter transformar imagem imagens foto fotos jpg jpeg png camera celular escanear digitalizar pdf word excel docx doc xlsx xls planilha documento texto txt office csv rtf odt ods tabela tabelas ocr exportar extrair salvar como formato",
    "aba11": "buscar procurar pesquisar achar localizar nome texto pagina extrair recortar ocr pessoa cliente indice indexar indexada rapida todas pastas todos pdfs",
    "aba3":  "renomear nomear renomeacao ocr codigo matricula identificar corrigir consertar ajustar nome conteudo sufixo sufixos trocar mudar terminacao tipo documento descricao planilha lista",
    "aba20": "listar lista codigos nomes arquivos txt contar quantos pessoas ler pdf paginas por pessoa identificar conteudo ocr extrair",
    "aba70": "classificar classificacao aprender aprendizado treinar treino memoria tipo tipos documento documentos atestado laudo contrato recibo emissor clinica hospital reconhecer identificar sugerir inteligente aprende correcao separar organizar triagem",
    "aba60": "formulario formularios preencher preenchimento campos campo achatar achatado flatten travar planilha mala direta modelo lote",
    "aba62": "comparar comparacao diferenca diferencas versao versoes antes depois contrato mudou alteracao alteracoes revisao word docx excel xlsx planilha planilhas pdf minuta tabela celula formula",
    "aba80": "bloquear bloqueio desbloquear proteger protecao senha criptografar cifrar travar trancar cadeado somente leitura nao editar nao copiar nao imprimir pdf word docx excel xlsx planilha abrir impedir edicao tirar remover liberar marca dagua d'agua logo logotipo escritorio timbre",
    "aba56": "digitalizacao digitalizar scanner scan escanear escaneado pilha lote separar separadora folha qr code qrcode codigo barras cortar dividir limpar branca brancas borda sombra pasta vigiada vigiar monitorar automatico sozinho hot folder",
    "aba40": "criar pasta pastas nova novo colaborador funcionario pessoa cliente pj regra regras subpastas modelo cadastrar cadastro admissao prontuario estrutura",
    "aba90": "ia inteligencia artificial assistente modelo local offline instalar baixar gerenciar regra mapa significado semantica llama qwen robo",
    "aba5":  "enviar pasta pastas prontuario atestado separar colaborador cliente rede mover copiar destino organizar guardar arquivar subpasta novo cadastro criar pasta",
}


# Palavras de um mesmo grupo são tratadas como equivalentes na pesquisa.
SINONIMOS = [
    "dividir divisor divisao dividido separar separador separacao cortar fatiar partir recortar segmentar split",
    "juntar junta unir uniao unificar unificado mesclar merge combinar agrupar",
    "renomear nomear renomeacao rename trocar corrigir",
    "remover excluir apagar deletar eliminar tirar retirar descartar",
    "girar rotacionar rodar virar inverter rotacao gire gira",
    "reordenar ordenar ordem organizar arrastar mover posicao",
    "inserir incluir colocar encaixar adicionar acrescentar",
    "duplicar repetir copiar copias clonar multiplicar",
    "ocultar esconder tarja censurar redigir grifar",
    "buscar procurar pesquisar achar localizar encontrar",
    "listar lista relacao",
    "intercalar alternar misturar",
    "extrair extracao tirar recortar",
]



def _raiz_palavra(p: str) -> str:
    """Raiz simples para comparar variações (dividir/divide/dividido → divid)."""
    for suf in ("amentos", "amento", "acoes", "acao", "ando", "endo", "indo", "adas", "idos",
                "ados", "ada", "ido", "ado", "ores", "ador", "ar", "er", "ir", "es", "or", "s", "e", "o", "a"):
        if p.endswith(suf) and len(p) - len(suf) >= 4:
            return p[: -len(suf)]
    return p



def _expandir_termo(termo: str) -> set:
    """O termo digitado + todos os sinônimos do grupo a que ele pertence."""
    termos = {termo}
    r = _raiz_palavra(termo)
    for grupo in SINONIMOS:
        palavras = grupo.split()
        if any(w == termo or (len(r) >= 4 and _raiz_palavra(w) == r) or (len(termo) >= 4 and w.startswith(termo))
               for w in palavras):
            termos.update(palavras)
    return termos



def _casar(termo: str, palavra: str, tolerar_erro: bool = True) -> float:
    """Quão bem `termo` casa com `palavra` (0 = não casa)."""
    if termo == palavra:
        return 1.0
    if len(termo) >= 3 and palavra.startswith(termo):
        return 0.9
    r1, r2 = _raiz_palavra(termo), _raiz_palavra(palavra)
    if len(r1) >= 4 and r1 == r2:
        return 0.85
    # mesma "raiz curta" (girar ~ girando/giro, juntar ~ junta/juntando, remover ~ remove/removidas)
    if len(termo) >= 5 and len(palavra) >= 4:
        raiz = termo[:-2] if len(termo) >= 6 else termo[:3]
        if len(raiz) >= 3 and palavra.startswith(raiz) and abs(len(palavra) - len(termo)) <= 5:
            return 0.8
    if tolerar_erro and len(termo) >= 5 and len(palavra) >= 5 and abs(len(termo) - len(palavra)) <= 1:
        sm = difflib.SequenceMatcher(None, termo, palavra)
        if sm.real_quick_ratio() >= 0.8 and sm.ratio() >= 0.82:      # erro de digitação
            return 0.7
    return 0.0



def pontuar_ferramenta(consulta: str, rotulo: str, descricao: str, categoria: str, chaves: str) -> float:
    """Pontuação de relevância (0 = não combina). Todos os termos digitados precisam casar."""
    tokens = [t for t in normalizar_texto(consulta).lower().split() if t]
    if not tokens:
        return 1.0
    campos = (
        (10.0, normalizar_texto(rotulo).lower().split()),
        (6.0,  normalizar_texto(chaves).lower().split()),
        (3.0,  normalizar_texto(descricao).lower().replace(",", " ").replace(".", " ").split()),
    )
    total = 0.0
    for tok in tokens:
        melhor = 0.0
        equivalentes = _expandir_termo(tok)
        for peso, palavras in campos:
            for pal in palavras:
                for eq in equivalentes:
                    q = _casar(eq, pal, tolerar_erro=(eq == tok))
                    if q:
                        # o termo digitado pesa mais que um sinônimo
                        melhor = max(melhor, peso * q * (1.0 if eq == tok else 0.75))
        if melhor == 0.0:
            return 0.0
        total += melhor
    return total



# ──────────────────────────────────────────────────────────────────────────────
#  APLICATIVO PRINCIPAL  (navegação lateral por categorias)
# ──────────────────────────────────────────────────────────────────────────────
class CentralPDFApp(_TkBase):
    # (categoria, [(chave_config, rótulo, ícone, descrição)])
    MENU = [
        ("EDITAR E PREPARAR", [
            ("aba8",  "Editar PDF (visual)", "📃", "Veja as páginas e arraste: remova, gire, reordene, duplique, insira ou substitua páginas (de outro PDF), acrescente páginas em branco, corte em partes, limite cada parte a X MB, comprima e escreva nas páginas (texto, carimbo, assinatura)."),
            ("aba2",  "Juntar PDFs",         "🔗", "Une os PDFs de uma pasta em um só: em sequência (com índice clicável, marcadores e numeração de folhas, se quiser) ou intercalando as páginas (frente e verso)."),
            ("aba24", "Preparar para protocolo", "🏛", "Numera folhas e aplica numeração Bates, reduz o tamanho e divide por MB (limite de upload do tribunal), torna pesquisável (OCR), endireita/gira páginas, junta várias páginas por folha, aplica carimbo, marca d'água e papel timbrado e higieniza o PDF (tira metadados, comentários, anexos e JavaScript) ou o blinda (vira só imagens, cifrado e sem permissão para editar)."),
            ("aba15", "Tarjar dados sensíveis", "🙈", "Cobre ou apaga nas páginas o que você marcar: valores (R$), nomes, CPF, NIT, RG, CNPJ, nascimento, telefone, e-mail."),
            ("aba80", "Bloquear arquivos", "🔒", "Coloca senha em PDF, Word e Excel: senha para ABRIR (criptografa) e/ou bloqueio da EDIÇÃO (no PDF, também copiar e imprimir). Tira o bloqueio de quem sabe a senha. Sempre grava uma cópia: o original não muda."),
            ("aba60", "Formulários", "📝", "Preenche formulários em PDF (na tela, ou um PDF por linha de uma planilha) e achata: transforma campos e comentários em conteúdo fixo da página."),
            ("aba62", "Comparar arquivos", "⚖", "Mostra o que mudou entre duas versões de um documento em PDF, Word ou Excel (até de tipos diferentes, como a minuta em Word e o PDF assinado): lista o que saiu e o que entrou, marca o texto nos PDFs e gera um relatório."),
            ("aba56", "Digitalização", "🖨", "Para o que vem do scanner: separa uma pilha digitalizada onde houver uma folha separadora com QR code (e gera essas folhas), limpa os scans (tira páginas em branco e a borda escura) e vigia uma pasta, tratando sozinho cada PDF novo."),
            ("aba31", "Automatizar em lote", "🧪", "Monte uma sequência de passos (remover brancas, girar, numerar, reduzir, dividir…), salve com um nome e aplique em TODOS os PDFs de uma pasta de uma vez."),
        ]),
        ("CONVERTER", [
            ("aba23", "Converter arquivos", "🔄", "PARA PDF: imagens, Word e Excel. DE PDF: imagens PNG/JPG, texto (.txt), Word (.docx) e Excel (.xlsx)."),
        ]),
        ("NOMES E PASTAS", [
            ("aba11", "Buscar texto ou nome", "🔎", "Encontra e extrai as páginas que contêm um nome ou texto (texto do PDF ou OCR); ou monte um índice das suas pastas e pesquise em todos os PDFs de uma vez, em segundos, por palavras ou por significado (descrevendo o assunto)."),
            ("aba3",  "Renomear arquivos",    "🏷", "Renomeia PDFs lendo o conteúdo (OCR) e cruzando com a planilha, pelo título do documento (PDFs digitais), corrige nomes, acrescenta sufixos ou troca o sufixo."),
            ("aba70", "Classificar documentos", "🧠", "O programa APRENDE com você: mostre exemplos (ou aponte uma pasta já organizada) e ele passa a sugerir o tipo de cada documento novo — atestado, laudo, contrato… — e quem emitiu, com um grau de confiança. Cada correção sua o deixa mais certeiro. Pode renomear (“Nome - TIPO”) ou separar em pastas por tipo. Tudo local, sem internet."),
            ("aba20", "Listar nomes e códigos", "📋", "Lista (sem repetir) os códigos e nomes que aparecem no nome dos arquivos ou no conteúdo do PDF."),
            ("aba40", "Criar pastas", "📁", "Cria a pasta de uma pessoa (ou de qualquer coisa) já com as subpastas de uma REGRA que você edita — ex.: Colaborador com Benefícios, Contrato, Documentos pessoais… — e, se quiser, já cadastra a pessoa na planilha."),
            ("aba5",  "Enviar para as pastas", "📨", "Envia cada arquivo para a pasta da pessoa certa (achada pelo nome do arquivo), seguindo o mapa de pastas que você monta; cria a pasta de uma pessoa nova."),
        ]),
        ("INTELIGÊNCIA ARTIFICIAL", [
            ("aba90", "IA no programa",      "🤖", "Mostra onde a inteligência artificial é usada, o que está instalado neste computador e abre cada recurso. Tudo opcional e local: nenhum documento sai do PC."),
        ]),
    ]

    # Passo a passo exibido no cartão “Como usar” de cada ferramenta
    COMO_USAR = {
        "aba8": ["Abra ou arraste um PDF. Clique nas páginas para selecionar (Ctrl/Shift para várias; ☑ Selecionar escolhe ímpares, pares, por texto…).",
                 "Use os botões: Remover, Girar, Multiplicar, Inserir ou Substituir (de outro PDF), Página em branco, ✍ Anotar e 🙈 Ocultar dados. Arraste as miniaturas para reordenar.",
                 "A faixa cinza ao lado de cada página corta ali (✂). À direita ficam as partes, o limite de MB e a compressão.",
                 "“Salvar partes” grava arquivos novos (o original não muda). Ctrl+Z desfaz."],
        "aba2": ["Em sequência: escolha a pasta e o nome do arquivo final; os PDFs são unidos em ordem natural (1, 2, 3 … 10, 11). Marque “Índice”, “Marcadores” e “Numerar folhas” para processos.",
                 "Intercalar: alterna as páginas de dois ou mais PDFs (frente e verso)."],
        "aba24": ["Cada sub-aba é uma ferramenta, com a própria pasta (ou 📄 um arquivo só). O original nunca é alterado.",
                  "Numerar folhas (fls. 1, 2…), Bates (PROC-000001), reduzir e dividir por MB (limite do tribunal), OCR pesquisável, endireitar páginas, várias páginas por folha, carimbo/marca d'água/timbre e higienizar (tirar metadados, comentários, anexos e JavaScript antes de enviar)."],
        "aba15": ["Escolha o arquivo ou a pasta e marque o que ocultar: valores, nome, CPF, RG, telefone, e-mail…",
                  "Grifar cobre de preto; Excluir remove o conteúdo de forma definitiva. OCR para páginas escaneadas.",
                  "Para um PDF só, veja também o painel 🙈 Ocultar dados no Editar PDF."],
        "aba31": ["Monte uma sequência de passos (remover brancas, girar, numerar, reduzir, dividir…) ou escolha uma receita pronta.",
                  "Informe a pasta e a de saída. Deixe “Apenas SIMULAR” ligado na primeira vez: o log mostra o que aconteceria.",
                  "Desligue a simulação e aplique em todos os PDFs. “Dividir em partes” precisa ser o último passo."],
        "aba23": ["PARA PDF: imagens, Word e Excel (Word/Excel usam o Office ou o LibreOffice; sem eles, .docx e planilhas saem pelo modo simples, sem a formatação completa). Um PDF com todos ou um por arquivo.",
                  "DE PDF: imagens PNG/JPG, texto, Word e Excel (cada tabela numa aba). Escaneados precisam do OCR ligado.",
                  "Escolha a pasta (ou 📄 arquivos, ou arraste) e a pasta de destino."],
        "aba11": ["Por nome ou texto: digite o nome (ou texto) e ajuste a tolerância; escolha buscar no conteúdo ou no nome do arquivo. As páginas achadas são extraídas para um novo PDF.",
                  "Índice de pastas: adicione as pastas com PDFs e clique em “Atualizar o índice” (só a 1ª vez demora; depois só entra o que mudou). Então pesquise em segundos em todas as pastas, veja a página e extraia as achadas.",
                  "Por significado (IA local, sem internet): marque “🧠 Preparar também a busca por significado”, escolha o modelo e atualize o índice. Aí, em “Pesquisar”, escolha “por significado” e descreva o assunto com as suas palavras (ex.: contrato de aluguel com multa por rescisão): ele acha as páginas que tratam disso mesmo escritas de outro jeito."],
        "aba70": ["Treinar: aponte uma pasta já organizada (uma subpasta por tipo, ou arquivos “Pessoa - TIPO.pdf”). 3 a 5 exemplos de cada tipo, de emissores diferentes, já ajudam.",
                  "Classificar: escolha os documentos novos e clique em Analisar. Verde = confiante, laranja = revisar, cinza = não reconheci. Dê 2 cliques em “Tipo sugerido” para corrigir e clique em “Aprender com esta lista”: o programa fica mais certeiro.",
                  "Memória: veja o que ele aprendeu, quanto acerta e quais emissores conhece; exporte para levar a outro PC."],
        "aba60": ["Preencher: escolha o PDF do formulário, clique no campo, digite o valor e “Aplicar”; “Salvar” grava um PDF novo. Com uma planilha, sai um PDF por linha (colunas com o mesmo nome dos campos).",
                  "Achatar: trava campos preenchidos e comentários como conteúdo fixo da página, numa pasta inteira."],
        "aba62": ["Escolha a versão antiga (A) e a nova (B), ou arraste os dois arquivos para a janela. Podem ser PDF, Word (.docx) ou Excel (.xlsx), até de tipos diferentes.",
                  "“Comparar” lista as diferenças e gera um relatório em PDF. Nos PDFs, o A sai marcado de vermelho (o que saiu) e o B de verde (o que entrou); no Excel sai também uma lista em planilha. PDF escaneado precisa passar pelo OCR antes."],
        "aba80": ["Bloquear: adicione os arquivos (ou arraste uma pasta), marque “Senha para ABRIR” e/ou “BLOQUEAR A EDIÇÃO”, digite as senhas e clique no botão. Sai uma cópia nova; o original não muda.",
                  "Anote as senhas: sem elas não há como recuperar o arquivo. Senha para abrir criptografa de verdade; o bloqueio de edição deixa o arquivo abrir, mas sem alterar (no PDF você escolhe o que continua liberado).",
                  "Em Word e Excel, a senha para abrir (e a edição do Word) usam o programa instalado no computador. Desbloquear: informe a(s) senha(s) que você sabe; senha errada recusa o arquivo e nada é gravado.",
                  "Quer um PDF que a pessoa só possa VER? Bloquear a edição é uma barreira simples; o caminho mais forte é Preparar para protocolo › Blindar, que transforma o PDF em imagens.",
                  "Marca d'água do escritório: marque a opção, escolha a imagem do logo uma vez (fica lembrada), o modelo e a intensidade; a miniatura mostra como fica. Pode ser usada junto com as senhas ou sozinha."],
        "aba3": ["Cada sub-aba é um jeito de renomear: pelo conteúdo (OCR + cadastro), corrigir nomes, acrescentar sufixos ou trocar o sufixo.",
                 "Escolha a pasta de origem e a de destino e confira o cadastro no topo. ↩ Desfazer volta o que foi renomeado."],
        "aba56": ["Separar por QR: imprima as folhas separadoras (🖨 Gerar), ponha uma antes de cada documento da pilha, digitalize tudo num PDF e use Separar: o PDF é cortado em cada folha.",
                  "Limpar scans: remove páginas em branco e a borda escura do scanner.  Pasta vigiada: escolha a pasta do scanner e uma ação; cada PDF novo é tratado sozinho e o original vai para “Processados”."],
        "aba40": ["Quer montar uma regra do zero? “✨ Regra com IA…” (IA local opcional) cria a lista de subpastas a partir de uma descrição em português.",
                  "Escolha a REGRA (já vêm “Colaborador (prontuário CLT)” e “PJ”). Para mudar a pasta raiz, o nome da pasta ou as subpastas, clique em ✎ Editar regra; ＋ Nova regra cria outra do zero.",
                  "Escreva o nome (e o código, cargo e admissão, se for cadastrar). A linha “Vai criar:” mostra onde a pasta ficará.",
                  "“Conferir” só mostra o que seria criado. “Criar pasta” cria a pasta e as subpastas (o que já existe é aproveitado) e, se marcado, acrescenta a pessoa ao cadastro. ↩ Desfazer volta tudo."],
        "aba20": ["Dos nomes dos arquivos: escolha a pasta com PDFs nomeados como “1234 - NOME.pdf” e clique em Listar.",
                  "Do conteúdo do PDF: escolha o PDF e como separar as pessoas; nada é dividido nem gravado."],
        "aba5": ["1) Em “🗂 Mapa de pastas”, diga onde ficam as pastas, ou use “📂 Importar da rede” a partir de uma pasta que já existe.",
                 "2) Escolha os arquivos e o destino (ex.: Prontuários › Ativos › 👤 pessoa › Benefícios) e clique em “Conferir”.",
                 "3) “Enviar” move ou copia, nunca sobrescreve e dá para desfazer. Sem dono claro, o arquivo não é enviado."],
        "aba90": ["Veja em “O que está instalado” se a IA já está pronta. “Instalar / gerenciar…” explica o que será baixado antes de qualquer download.",
                  "Em “Onde a IA é usada”, cada botão leva direto ao recurso. Sem a IA instalada, o resto do programa funciona normalmente."],
    }

    def __init__(self):
        definir_app_id("CentralPDF.CentralPDF")
        super().__init__()
        self.title(f"Central de PDFs   ·   v{VERSAO}")
        aplicar_icone(self, "central_pdf.ico")
        primeira_vez = not os.path.exists(CONFIG_FILE)          # 1ª instalação: ainda não existe a configuração
        self.config_data = self.carregar_config()
        self.geometry(self.config_data.get("geometria", tam_janela(self, 1180, 800)))
        self.minsize(*caber(self, 900, 560))

        self.style = aplicar_tema(self)

        self.var_planilha_global = tk.StringVar(
            value=self.config_data.get("planilha_funcionarios", "")
        )
        caminhos.vincular(self.var_planilha_global, "planilha_funcionarios")   # planilha única para todos os programas
        self.var_busca_menu = tk.StringVar()
        self._recolhidas = set(self.config_data.get("categorias_recolhidas", []))
        self._ativa = None
        self._nav_itens = {}      # chave -> (frame, labels...)
        self._nav_cats = {}       # categoria -> (cabecalho, [chaves])

        self._nav_oculta = bool(self.config_data.get("nav_oculta", False))     # True = menu recolhido (só ícones)
        self._montar_estrutura()
        self._criar_abas()
        vc.trocar_emojis(self.area, PALETA, esc)
        self._montar_menu()
        self.var_busca_menu.trace_add("write", lambda *_: self._montar_menu())
        self.var_planilha_global.trace_add("write", lambda *_: self._atualizar_status_planilha())
        self._atualizar_status_planilha()

        self.bind_all("<Control-s>", lambda e: self._ctrl_s())
        self.bind_all("<Control-k>", lambda e: self._focar_busca())
        self.bind_all("<Control-z>", lambda e: self.aba8.desfazer() if self._mesa_sem_texto() else None)
        self.bind_all("<Control-y>", lambda e: self.aba8.refazer() if self._mesa_sem_texto() else None)
        self.bind_all("<Control-Z>", lambda e: self.aba8.refazer() if self._mesa_sem_texto() else None)
        self.bind_all("<F1>", lambda e: self.aba8.mostrar_atalhos())
        self.bind_all("<Control-b>", lambda e: self._alternar_nav())
        for _tecla, _passo in (("<Control-plus>", 1), ("<Control-equal>", 1), ("<Control-KP_Add>", 1),
                               ("<Control-minus>", -1), ("<Control-KP_Subtract>", -1)):
            self.bind_all(_tecla, lambda e, p=_passo: self._mudar_zoom(zoom_vizinho(p)))
        self.bind_all("<Control-Key-0>", lambda e: self._mudar_zoom(100))
        self.protocol("WM_DELETE_WINDOW", self.ao_fechar)
        self.bind_all("<Control-h>", lambda e: self._alternar_topo())
        self.bind("<F11>", self._alternar_tela_cheia)
        self.bind("<Escape>", lambda e: self.attributes("-fullscreen", False) if self.attributes("-fullscreen") else None)

        inicial = self.config_data.get("ultima_ferramenta", "aba8")
        self.mostrar(inicial if inicial in self.abas else "aba8")

        self._topo_oculto = bool(self.config_data.get("topo_oculto", primeira_vez))      # 1ª instalação: começa limpo
        if self._topo_oculto:
            self.topo.pack_forget()
        self._atualizar_rotulo_topo()
        self._nav_oculta = bool(self.config_data.get("nav_oculta", False))
        self._aplicar_nav()
        if TEM_DND:
            try:
                for w in (self, self._direita, self.area):
                    w.drop_target_register(DND_FILES)
                    w.dnd_bind("<<Drop>>", self._ao_soltar_arquivos)
            except Exception as e:
                print(f"Arrastar e soltar indisponível: {e}")
        elif TEM_DROP_NATIVO:                              # sem tkinterdnd2: usa o gancho do próprio Windows
            self._drop = drop_nativo.habilitar(self, lambda c: self._tratar_arquivos_soltos(c))
        # avisa (sem travar a tela) se há versão mais nova na pasta de atualização configurada
        cpdf_versao.verificar_em_segundo_plano(self, NOME_PROGRAMA, VERSAO, self._avisar_nova_versao)
        if tutorial_automatico("central", primeira_vez):        # tutorial rápido e pulável, só na 1ª instalação
            self.after(1500, self._abrir_tutorial)
        if self.config_data.get("maximizada", True):          # abre em tela cheia (janela maximizada) por padrão
            try:
                self.state("zoomed")
            except Exception:
                pass

    # ── estrutura geral ──────────────────────────────────────────────────────
    def _montar_estrutura(self):
        # Barra lateral
        self.nav = tk.Frame(self, bg=COR_NAV, width=esc(230))
        self.nav.pack(side="left", fill="y")
        self.nav.pack_propagate(False)

        # menu RETRÁTIL: aberto (texto) ou recolhido (só os ícones, faixa estreita) — ☰ ou Ctrl+B
        def _rotulo_icone(master, nome, cor, lado, reserva, **opcoes):
            """tk.Label só com o ícone (ou o caractere de reserva, se o ícone faltar)."""
            img = vc.icone(master, nome, cor, esc(lado))
            if img is not None:
                return tk.Label(master, image=img, bg=COR_NAV, **opcoes)
            return tk.Label(master, text=reserva, bg=COR_NAV, fg=cor, font=(FONTE, 12, "bold"), **opcoes)

        self._nav_cab = tk.Frame(self.nav, bg=COR_NAV)
        self._nav_cab.pack(fill="x")
        self._nav_mini = tk.Frame(self.nav, bg=COR_NAV)                    # cabeçalho do menu recolhido (fica oculto por ora)
        _bm = _rotulo_icone(self._nav_mini, "navigation", COR_NAV_MARCA, 20, "▸", cursor="hand2", pady=10)
        _bm.pack(fill="x")
        _bm.bind("<Button-1>", lambda e: self._alternar_nav())
        self._dica_nav(_bm, "Expandir o menu (Ctrl+B)")
        _linha_marca = tk.Frame(self._nav_cab, bg=COR_NAV)
        _linha_marca.pack(fill="x", padx=(esc(14), esc(12)), pady=(esc(12), esc(8)))
        _rec = _rotulo_icone(_linha_marca, "navigation", COR_NAV_TITULO, 18, "◂", cursor="hand2", padx=2)
        _rec.pack(side="right")
        _rec.bind("<Button-1>", lambda e: self._alternar_nav())
        self._dica_nav(_rec, "Recolher o menu (Ctrl+B)")
        _marca = tk.Label(_linha_marca, text="Central PDF", bg=COR_NAV, fg=COR_NAV_MARCA, font=(FONTE, 14, "bold"), anchor="w")
        _img_marca = vc.icone(_marca, "document", COR_NAV_MARCA, esc(22))
        if _img_marca is not None:
            _marca.configure(image=_img_marca, compound="left", text="  Central PDF")
        _marca.pack(side="left")

        moldura = vc.CaixaArredondada(self._nav_cab, COR_NAV, COR_NAV_BUSCA, COR_NAV_BUSCA_BORDA, esc(34), esc(8), esc(9))
        moldura.pack(fill="x", padx=esc(10), pady=(0, esc(2)))
        caixa = moldura.dentro
        _lupa = _rotulo_icone(caixa, "search", COR_NAV_TITULO, 15, "🔍")
        _lupa.configure(bg=COR_NAV_BUSCA)
        _lupa.pack(side="left")
        _atalho = tk.Label(caixa, text="Ctrl+K", bg=COR_NAV_BUSCA, fg=COR_NAV_TITULO, font=(FONTE, 8), cursor="hand2")
        _atalho.pack(side="right")
        self.ent_busca = tk.Entry(caixa, textvariable=self.var_busca_menu, bg=COR_NAV_BUSCA, fg=COR_NAV_BUSCA_TXT,
                                  insertbackground=COR_NAV_BUSCA_TXT, relief="flat", font=(FONTE, 10), width=1,
                                  highlightthickness=0, bd=0)
        self.ent_busca.pack(side="left", fill="x", expand=True, padx=esc(6))
        # dica dentro da caixa (some ao digitar)
        self._dica_busca = tk.Label(caixa, text="O que você quer fazer?", bg=COR_NAV_BUSCA, fg=COR_NAV_TITULO,
                                    font=(FONTE, 9), cursor="hand2", bd=0, padx=0, pady=0)
        self._dica_busca.place(in_=self.ent_busca, x=0, rely=0.5, anchor="w")
        # a caixa é um atalho para a paleta de comandos (a mesma do Ctrl+K): clicar abre a busca de ações e ferramentas
        for _w in (moldura, caixa, _lupa, _atalho, self.ent_busca, self._dica_busca):
            _w.bind("<Button-1>", lambda e: (self.abrir_paleta(), "break")[1])
        self.ent_busca.configure(state="readonly", cursor="hand2", readonlybackground=COR_NAV_BUSCA)

        def _atualizar_dica(*_):
            if self.var_busca_menu.get():
                self._dica_busca.place_forget()
            else:
                self._dica_busca.place(in_=self.ent_busca, x=0, rely=0.5, anchor="w")
        self.var_busca_menu.trace_add("write", _atualizar_dica)
        self.ent_busca.bind("<Escape>", lambda e: self.var_busca_menu.set(""))
        self.ent_busca.bind("<Return>", self._abrir_primeiro_resultado)

        # Menu rolável
        corpo = tk.Frame(self.nav, bg=COR_NAV)
        corpo.pack(fill="both", expand=True)
        self._nav_corpo = corpo
        self._nav_canvas = tk.Canvas(corpo, bg=COR_NAV, highlightthickness=0, bd=0)
        self._nav_canvas.pack(fill="both", expand=True)
        self.menu_frame = tk.Frame(self._nav_canvas, bg=COR_NAV)
        self._nav_win = self._nav_canvas.create_window((0, 0), window=self.menu_frame, anchor="nw")
        self.menu_frame.bind("<Configure>", lambda e: self._nav_canvas.configure(
            scrollregion=self._nav_canvas.bbox("all")))
        self._nav_canvas.bind("<Configure>", lambda e: self._nav_canvas.itemconfig(
            self._nav_win, width=e.width))

        rolagem_da_roda(self._nav_canvas)            # roda e touchpad, também com o ponteiro sobre os botões do menu

        item_visual = vc.ItemMenu(self.nav, "Visual do programa", "color", "🎨", PALETA, esc, FONTE)
        item_visual.pack(side="bottom", fill="x", padx=esc(8), pady=(0, esc(6)))
        self._nav_visual = item_visual
        item_visual.bind("<Button-1>", lambda e: self._abrir_visual())
        item_visual.bind("<Enter>", lambda e: item_visual.estado(passando=True), add="+")
        item_visual.bind("<Leave>", lambda e: item_visual.estado(passando=False), add="+")

        # Lado direito
        direita = ttk.Frame(self)
        direita.pack(side="left", fill="both", expand=True)
        self._direita = direita

        faixa = ttk.Frame(direita)
        faixa.pack(fill="x", padx=16, pady=(6, 2))

        def _na_faixa(texto, nome, comando):
            b = ttk.Button(faixa, text=texto, style="Faixa.TButton", command=comando, takefocus=False)
            if nome:
                vc.com_icone(b, nome, COR_ACENTO_ESC, esc(16))
            return b

        self.lbl_toggle_nav = _na_faixa("", "navigation", self._alternar_nav)
        self.lbl_toggle_nav.pack(side="left", padx=(0, esc(8)))
        self.lbl_toggle_topo = _na_faixa("", None, self._alternar_topo)
        self.lbl_toggle_topo.pack(side="right")
        _na_faixa(" Buscar ação  (Ctrl+K)", "search", self.abrir_paleta).pack(side="left", padx=(0, esc(8)))
        self.lbl_mais = _na_faixa(" Mais", "more_horizontal", lambda: self._menu_mais(None))
        self.lbl_mais.pack(side="right", padx=(0, esc(8)))
        # zoom do programa:  A−  100%  A+   (também Ctrl − / Ctrl + / Ctrl 0)
        zoom_f = ttk.Frame(faixa)
        zoom_f.pack(side="right", padx=(0, esc(10)))
        for _txt, _cmd in (("A＋", lambda: self._mudar_zoom(zoom_vizinho(1))), (f"{zoom_usuario()}%", lambda: self._mudar_zoom(100)),
                           ("A－", lambda: self._mudar_zoom(zoom_vizinho(-1)))):
            ttk.Button(zoom_f, text=_txt, style="Faixa.TButton", command=_cmd, takefocus=False).pack(side="right")
        _arraste = ttk.Label(faixa, style="Suave.TLabel",
                             text=("Arraste arquivos para a janela"
                                   if (TEM_DND or TEM_DROP_NATIVO) else "Para arrastar arquivos para a janela, instale:  pip install tkinterdnd2"))
        _img_arraste = vc.icone(_arraste, "document_add", COR_TEXTO_SUAVE, esc(16))
        if _img_arraste is not None:
            _arraste.configure(image=_img_arraste, compound="left", text=" " + str(_arraste.cget("text")))
        _arraste.pack(side="left", padx=(esc(4), 0))
        self.topo = ttk.Frame(direita)           # tudo que dá para ocultar fica aqui dentro
        self.topo.pack(fill="x")

        # Planilha global
        barra = ttk.Frame(self.topo)
        barra.pack(fill="x", padx=16, pady=(12, 0))
        ttk.Label(barra, text="Cadastro (planilha de pessoas) — opcional, para buscar por código ou nome:",
                  style="Suave.TLabel").pack(side="left")
        self.lbl_planilha_ok = ttk.Label(barra, text="")
        self.lbl_planilha_ok.pack(side="right")

        linha = ttk.Frame(self.topo)
        linha.pack(fill="x", padx=16, pady=(2, 4))
        ttk.Entry(linha, textvariable=self.var_planilha_global).pack(side="left", fill="x", expand=True)
        ttk.Button(linha, text="Procurar…", style="Barra.TButton", command=self._escolher_planilha).pack(side="left", padx=(6, 0))
        ttk.Button(linha, text="Abrir", style="Barra.TButton", command=self._abrir_planilha).pack(side="left", padx=(6, 0))
        ttk.Button(linha, text="Criar nova", style="Barra.TButton",
                   command=lambda: criar_cadastro_novo(self, self.var_planilha_global)).pack(side="left", padx=(6, 0))
        ttk.Frame(self.topo, height=6).pack()               # (os botões de configuração agora ficam no menu “⋯ Mais” da faixa de cima)

        ttk.Separator(self.topo).pack(fill="x", padx=16)

        # Cabeçalho da ferramenta
        self.cab = ttk.Frame(self.topo)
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
        self._como_aberto = bool(self.config_data.get("como_usar_aberto", False))

        # Rodapé: só aparece quando há o que dizer (aviso rápido ou nova versão); no resto do tempo não ocupa espaço
        rodape = ttk.Frame(direita)
        self._frame_rodape = rodape
        self.lbl_rodape = ttk.Label(rodape, text="", style="Suave.TLabel", foreground=COR_OK)
        self.lbl_rodape.pack(side="left")
        self.lbl_atualizacao = tk.Label(rodape, text="", fg=COR_AVISO, bg=COR_FUNDO, cursor="hand2",
                                        font=(FONTE, 9, "bold"))
        self.lbl_atualizacao.pack(side="left", padx=14)

        # Área onde as ferramentas aparecem
        self.area = ttk.Frame(direita)
        self.area.pack(fill="both", expand=True, padx=8)

    def _abrir_tutorial(self):
        """Tutorial de 5 passos (pulável). Cada passo mostra a ferramenta explicada."""
        def ir(chave):
            return lambda: (self.mostrar(chave) if chave in self.abas else None)
        passos = [
            ("Bem-vindo ao Central PDF", "Tudo fica no menu da esquerda, em 3 grupos: Editar e preparar, Converter e Nomes e pastas.\n\n"
             "No alto do menu, DIGITE O QUE VOCÊ QUER FAZER com suas palavras (ex.: “diminuir o pdf para mandar no tribunal”) "
             "e o programa indica a ferramenta. Atalho: Ctrl+K.", ir("aba8")),
            ("Editar PDF (visual)", "Abra ou ARRASTE um PDF e veja as páginas: gire, remova, reordene, duplique, insira páginas de outro PDF, "
             "corte em partes e limite o tamanho (MB).\n\nO botão “Ocultar dados” cobre CPF, valores, nomes e outros dados sensíveis, "
             "até em PDF escaneado. O arquivo original nunca é alterado.", ir("aba8")),
            ("Arraste arquivos para a janela", "Em qualquer tela você pode arrastar PDFs ou fotos para a janela e escolher a ferramenta.\n\n"
             "Juntar PDFs, Converter, Tarjar e Automatizar em lote trabalham com pastas inteiras. "
             "Cada ferramenta tem um “Como usar” curtinho no alto.", ir("aba2")),
            ("Nomes e pastas", "Renomear, Listar e Enviar para as pastas usam o CADASTRO (a planilha de pessoas, opcional) lá em cima. "
             "Em “Formato do cadastro” você diz quais colunas são o código e o nome.\n\n"
             "No “Mapa de pastas” você desenha onde ficam as pastas; o programa envia cada arquivo para a pasta da pessoa certa. "
             "Dá para conferir antes e desfazer depois.", ir("aba5")),
            ("Deixe do seu jeito", "🎨 Visual: 12 temas e zoom de 75% a 150% (ou Ctrl + / Ctrl −).\n"
             "☰ Recolher menu (Ctrl+B) deixa só os ícones e libera espaço.\n"
             "ℹ Versão › Outros programas: instala o Renomear Docs e atualiza tudo.\n"
             "💬 Sugestão: manda uma ideia ou problema.\n\n"
             "Para ver este tutorial de novo, clique em ❓ Tutorial.", ir("aba8")),
        ]
        dialogo_tutorial(self, "Tutorial — Central PDF", passos, chave="central")

    def _abrir_visual(self):
        """Janela dos 5 visuais; aplicar reinicia o programa (salvando antes as configurações)."""
        def _pode():
            if getattr(self.abas.get("aba8"), "modificado", False):
                return messagebox.askyesno("Visual", "O Editar PDF tem alterações que ainda não foram salvas.\n"
                                           "Reiniciar descarta essas alterações. Continuar?", parent=self)
            return True
        dialogo_visual(self, antes_de_reiniciar=self.salvar_todas_configuracoes, pode_reiniciar=_pode)

    def _avisar_nova_versao(self, r):
        self.lbl_atualizacao.config(text=f"⬆ Nova versão {r['nova']} disponível — clique aqui")
        self._atualizar_rodape()
        self.lbl_atualizacao.bind("<Button-1>", lambda e: cpdf_versao.dialogo_sobre(
            self, NOME_PROGRAMA, VERSAO, str(PASTA_PROGRAMA)))

    # ── parte superior ocultável / tela cheia ────────────────────────────────
    def _atualizar_rotulo_topo(self):
        texto = "Mostrar parte superior (Ctrl+H)" if self._topo_oculto else "Ocultar parte superior (Ctrl+H)"
        self.lbl_toggle_topo.config(text=" " + texto)
        vc.com_icone(self.lbl_toggle_topo, "chevron_right" if self._topo_oculto else "chevron_down", COR_ACENTO_ESC, esc(14))

    # ── menu lateral ocultável e zoom ────────────────────────────────────────
    def _atualizar_rotulo_nav(self):
        self.lbl_toggle_nav.config(text=(" Expandir menu (Ctrl+B)" if self._nav_oculta else " Recolher menu (Ctrl+B)"))

    def _dica_nav(self, widget, texto):
        """Dica flutuante simples (soma-se ao hover do item, não o substitui)."""
        est = {"j": None}

        def mostrar(_e=None):
            if est["j"] or not texto:
                return
            est["j"] = tw = tk.Toplevel(widget)
            tw.wm_overrideredirect(True)
            tw.wm_geometry(f"+{widget.winfo_rootx() + widget.winfo_width() + 6}+{widget.winfo_rooty() + 2}")
            tk.Label(tw, text=texto, bg=COR_AJUDA_BG, fg=COR_TEXTO, relief="solid", bd=1, padx=6, pady=2, font=(FONTE, 9)).pack()

        def esconder(_e=None):
            if est["j"]:
                est["j"].destroy()
                est["j"] = None
        widget.bind("<Enter>", mostrar, add="+")
        widget.bind("<Leave>", esconder, add="+")
        widget.bind("<Button-1>", esconder, add="+")

    def _aplicar_nav(self):
        """Mostra o menu aberto (texto) ou recolhido (só ícones, faixa estreita)."""
        rec = self._nav_oculta
        self.nav.config(width=esc(58) if rec else esc(230))
        self._nav_cab.pack_forget()
        self._nav_mini.pack_forget()
        self._nav_visual.pack_forget()
        if rec:
            self._nav_mini.pack(fill="x", before=self._nav_corpo)
        else:
            self._nav_cab.pack(fill="x", before=self._nav_corpo)
        self._nav_visual.recolhido = rec
        self._nav_visual.pack(side="bottom", fill="x", before=self._nav_corpo, padx=esc(4) if rec else esc(8), pady=(0, esc(6)))
        self._nav_visual.desenhar()
        self._montar_menu()
        self._atualizar_rotulo_nav()

    def _alternar_nav(self):
        self._nav_oculta = not self._nav_oculta
        self._aplicar_nav()

    def _focar_busca(self):
        self.abrir_paleta()

    # ── paleta de comandos (Ctrl+K) ──────────────────────────────────────────
    def abrir_paleta(self, texto=""):
        """Caixa de busca única: ações do Editar PDF (dividir, girar, numerar…), ferramentas e ajustes do programa."""
        ant = getattr(self, "_paleta", None)
        if ant is not None:
            try:
                if ant.winfo_exists():
                    ant.destroy()
            except tk.TclError:
                pass
        self._paleta = Paleta(self, self._itens_paleta, texto)

    def _comandos_programa(self):
        def c(titulo, acao, atalho="", palavras=""):
            return {"titulo": titulo, "grupo": "Programa", "atalho": atalho, "palavras": palavras, "acao": acao, "req": ""}
        return [
            c("Mudar o visual (cores)", self._abrir_visual, "", "visual tema cores aparencia escuro claro estilo"),
            c("Aumentar o tamanho do programa (zoom)", lambda: self._mudar_zoom(zoom_vizinho(1)), "Ctrl +", "zoom aumentar tamanho letras maior"),
            c("Diminuir o tamanho do programa (zoom)", lambda: self._mudar_zoom(zoom_vizinho(-1)), "Ctrl −", "zoom diminuir tamanho letras menor"),
            c("Recolher / abrir o menu lateral", self._alternar_nav, "Ctrl+B", "menu lateral recolher abrir esconder barra"),
            c("Mostrar / ocultar a parte superior", self._alternar_topo, "Ctrl+H", "parte superior cadastro ocultar mostrar topo"),
            c("Tela cheia", self._alternar_tela_cheia, "F11", "tela cheia maximizar"),
            c("Cadastro (planilha de pessoas)…", self._mostrar_cadastro, "", "cadastro planilha pessoas colaboradores clientes"),
            c("Formato do cadastro…", lambda: dialogo_cadastro(self, self.var_planilha_global, ao_salvar=self._atualizar_status_planilha),
              "", "cadastro formato colunas planilha"),
            c("Caminhos e pastas padrão…", lambda: caminhos.dialogo(self), "", "caminhos pastas padrao rede configuracao"),
            c("IA no programa (onde é usada, instalar, remover)", self._abrir_ia, "", "ia inteligencia artificial local modelo llama qwen instalar baixar testar remover assistente"),
            c("Abrir o tutorial", self._abrir_tutorial, "", "tutorial ajuda como usar passo a passo"),
            c("Buscar atualização / sobre o programa", lambda: cpdf_versao.dialogo_sobre(self, NOME_PROGRAMA, VERSAO, str(PASTA_PROGRAMA)),
              "", "atualizar atualizacao versao sobre nova"),
            c("Enviar uma sugestão", lambda: cpdf_versao.abrir_sugestao(NOME_PROGRAMA, VERSAO), "", "sugestao feedback problema ideia"),
        ]

    SUGESTOES_PALETA = ("abrir", "cortar_n", "dividir_mb", "girar_d", "remover", "num_fls", "comprimir", "enviar")

    def _itens_paleta(self, consulta):
        """Resultados da paleta: [{titulo, detalhe, atalho, secao, ativo, acao}] — ações primeiro, depois ferramentas."""
        consulta = (consulta or "").strip()
        mesa = self.aba8
        tem_pdf, tem_sel = bool(getattr(mesa, "itens", None)), bool(getattr(mesa, "sel", None))

        def da_mesa(cmd):
            def _run():
                if self._ativa != "aba8":
                    self.mostrar("aba8")
                cmd["acao"]()
            return _run

        pontuados = []
        for cmd in list(mesa.comandos()) + self._comandos_programa():
            da_mesa_ = cmd["grupo"] != "Programa"
            motivo = ""
            if da_mesa_ and cmd["req"] in ("pdf", "sel") and not tem_pdf:
                motivo = "abra um PDF"
            elif da_mesa_ and cmd["req"] == "sel" and not tem_sel:
                motivo = "selecione páginas"
            if consulta:
                pts = pontuar_ferramenta(consulta, cmd["titulo"], "", cmd["grupo"], cmd["palavras"])
                if pts <= 0:
                    continue
                if motivo:                                       # sem PDF aberto pesa mais do que sem seleção
                    pts *= 0.6 if motivo == "abra um PDF" else 0.85
            else:
                pts = 0
            pontuados.append((pts, cmd, motivo, da_mesa_))
        if consulta:
            pontuados.sort(key=lambda t: -t[0])
            corte = pontuados[0][0] * 0.5 if pontuados else 0          # some o que combina bem menos que o melhor resultado
            escolhidos = [t for t in pontuados[:7] if t[0] >= corte]
            secao_a = "Ações"
        else:
            por_id = {t[1]["id"]: t for t in pontuados if t[3] and "id" in t[1]}
            escolhidos = [por_id[i] for i in self.SUGESTOES_PALETA if i in por_id][:6]
            secao_a = "Sugestões"
        itens = []
        for _p, cmd, motivo, da_mesa_ in escolhidos:
            det = cmd["grupo"] + ((" · " + motivo) if motivo else "")
            itens.append({"titulo": cmd["titulo"], "detalhe": det, "atalho": cmd["atalho"], "secao": secao_a,
                          "ativo": not motivo, "acao": da_mesa(cmd) if da_mesa_ else cmd["acao"]})
        # ferramentas do menu lateral (e suas sub-abas)
        alvos = []
        if consulta:
            alvos = [(r["chave"], r["sub"], r.get("motivo", "")) for r in buscar_intencao(consulta, 4) if r["chave"] in self.abas]
            if not alvos:
                achados = []
                for cat, its in self.MENU:
                    for chave, rotulo, _ic, desc in its:
                        pts = pontuar_ferramenta(consulta, rotulo, desc, cat, PALAVRAS_CHAVE.get(chave, ""))
                        if pts > 0:
                            achados.append((pts, chave))
                achados.sort(key=lambda t: -t[0])
                alvos = [(ch, None, "") for _p, ch in achados[:4]]
        else:
            alvos = [(ch, None, "") for _cat, its in self.MENU for ch, *_r in its][:5]
        for chave, sub, motivo in alvos:
            icone, rotulo, subr = self._rotulo_alvo(chave, sub)
            itens.append({"titulo": f"{icone}  {rotulo}" + (f"  ▸  {subr}" if subr else ""), "detalhe": motivo, "atalho": "",
                          "secao": "Ferramentas", "ativo": True, "acao": (lambda c=chave, s=sub: self._abrir_alvo(c, s))})
        if consulta and not itens:
            self._anotar_busca_sem_resposta(consulta)
        return itens

    def _abrir_ia(self):
        self.mostrar("aba90")

    def _mostrar_cadastro(self):
        if self._topo_oculto:
            self._alternar_topo()

    def _menu_mais(self, ev=None):
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="🔍 Buscar ação ou ferramenta…", accelerator="Ctrl+K", command=self.abrir_paleta)
        m.add_command(label="⌨ Atalhos do teclado", accelerator="F1", command=self.aba8.mostrar_atalhos)
        m.add_separator()
        m.add_command(label="📋 Cadastro (planilha de pessoas)…", command=self._mostrar_cadastro)
        m.add_command(label="⚙ Formato do cadastro…", command=lambda: dialogo_cadastro(
            self, self.var_planilha_global, ao_salvar=self._atualizar_status_planilha))
        m.add_command(label="⚙ Caminhos…", command=lambda: caminhos.dialogo(self))
        m.add_command(label="🎨 Visual…", command=self._abrir_visual)
        m.add_command(label="🤖 IA no programa…", command=self._abrir_ia)
        m.add_separator()
        m.add_command(label="❓ Tutorial", command=self._abrir_tutorial)
        m.add_command(label="💬 Enviar sugestão", command=lambda: cpdf_versao.abrir_sugestao(NOME_PROGRAMA, VERSAO))
        m.add_command(label=f"ℹ Versão {VERSAO} · buscar atualização", command=lambda: cpdf_versao.dialogo_sobre(
            self, NOME_PROGRAMA, VERSAO, str(PASTA_PROGRAMA)))
        if ev is None:                                          # aberto pelo botão “Mais”: logo abaixo dele
            m.tk_popup(self.lbl_mais.winfo_rootx(), self.lbl_mais.winfo_rooty() + self.lbl_mais.winfo_height())
        else:
            m.tk_popup(ev.x_root, ev.y_root)

    def _mesa_sem_texto(self):
        """True se o Editar PDF está na tela e o foco não está num campo de texto (aí Ctrl+Z é do campo)."""
        if self._ativa != "aba8":
            return False
        try:
            w = self.focus_get()
        except (KeyError, tk.TclError):
            return True
        return not isinstance(w, (tk.Entry, ttk.Entry, tk.Text, ttk.Spinbox, ttk.Combobox, tk.Listbox))

    def _ctrl_s(self):
        if self._mesa_sem_texto() and getattr(self.aba8, "itens", None):
            self.aba8.salvar()
        else:
            self.btn_salvar_clicado()

    def _mudar_zoom(self, novo):
        def _pode():
            if getattr(self.abas.get("aba8"), "modificado", False):
                return messagebox.askyesno("Tamanho", "O Editar PDF tem alterações que ainda não foram salvas.\n"
                                           "Mudar o tamanho reinicia o programa e descarta essas alterações. Continuar?", parent=self)
            return True
        mudar_zoom_e_reiniciar(self, novo, antes=self.salvar_todas_configuracoes, pode=_pode)

    def _alternar_topo(self):
        self._topo_oculto = not self._topo_oculto
        if self._topo_oculto:
            self.topo.pack_forget()
        else:
            self.topo.pack(fill="x", before=self.area)
        self._atualizar_rotulo_topo()

    def _alternar_tela_cheia(self, _e=None):
        try:
            self.attributes("-fullscreen", not bool(self.attributes("-fullscreen")))
        except Exception:
            pass

    # ── arrastar e soltar arquivos ───────────────────────────────────────────
    def _ao_soltar_arquivos(self, event):
        try:
            caminhos = [p for p in self.tk.splitlist(event.data) if p]
        except Exception:
            caminhos = [str(event.data)]
        self.after(20, lambda: self._tratar_arquivos_soltos(caminhos))
        return getattr(event, "action", None)

    def _alvos_para_arrastar(self):
        """[(rótulo, chave_do_menu, aba_do_menu, instância_que_recebe)] das ferramentas que aceitam um arquivo."""
        alvos = []
        for _cat, itens in self.MENU:
            for chave, rotulo, _icone, _desc in itens:
                aba = self.abas.get(chave)
                if aba is None:
                    continue
                if isinstance(aba, AbaGrupo):
                    for _ch, inst in aba.partes:
                        if getattr(inst, "aceita_arquivos", lambda: False)():
                            alvos.append((f"{rotulo}   ▸   {aba.nb.tab(inst, 'text').strip()}", chave, aba, inst))
                elif getattr(aba, "aceita_arquivos", lambda: False)():
                    alvos.append((rotulo, chave, aba, aba))
        return alvos

    def _clique_menu(self, e, chave):
        """Clique numa ferramenta da barra lateral. Com SHIFT e com PDF na mesa, a ferramenta já abre usando o que está
        na mesa (com as edições), sem passar por “Enviar para…”."""
        if (e.state & 0x0001) and chave != "aba8" and getattr(self.aba8, "itens", None):
            self.aba8.enviar_para_ferramenta(chave)
            return
        self.mostrar(chave)

    def _enviar_da_mesa(self, caminhos, pasta_saida, chave=None):
        """O que está na mesa (já gravado em temporários) vai para a ferramenta que a pessoa escolher
        (ou, com `chave`, para a ferramenta clicada na barra lateral com Shift)."""
        compat = [a for a in self._alvos_para_arrastar() if a[1] != "aba8"
                  and ".pdf" in getattr(a[3], "EXTS_ACEITAS", (".pdf",))]
        if chave:
            do_menu = [a for a in compat if a[1] == chave]
            if not do_menu:
                nome = next((r for _c, itens in self.MENU for k, r, _i, _d in itens if k == chave), chave)
                messagebox.showinfo("Usar o que está na mesa",
                                    f"“{nome}” não recebe PDF direto da mesa.\n\nO clique normal (sem Shift) abre a ferramenta; "
                                    "ou use “↗ Enviar para…” para ver as que aceitam.")
                return
            atual = None
            aba_g = do_menu[0][2]
            if isinstance(aba_g, AbaGrupo):
                try:
                    atual = aba_g.nb.nametowidget(aba_g.nb.select())     # sub-aba que já está aberta, se aceitar PDF
                except Exception:
                    atual = None
            escolhido = next((a for a in do_menu if a[3] is atual), do_menu[0])
        elif not compat:
            messagebox.showinfo("Enviar para…", "Nenhuma ferramenta aceita receber arquivos.")
            return
        else:
            escolhido = self._perguntar_ferramenta(caminhos, compat, titulo="Enviar para… (o que está na mesa)")
        if not escolhido:
            return
        _rotulo, chave, aba, inst = escolhido
        self.mostrar(chave)
        if isinstance(aba, AbaGrupo):
            aba.nb.select(inst)
        try:
            msg = inst.receber_arquivos(caminhos)
        except Exception as e:
            messagebox.showerror("Enviar para…", f"Não consegui entregar à ferramenta:\n{e}")
            return
        for nome in ("var_saida", "var_destino", "var_dest", "var_pasta_saida"):          # o resultado vai para a pasta de saída da mesa
            v = getattr(inst, nome, None)
            if isinstance(v, tk.StringVar) and not v.get().strip() and pasta_saida:
                v.set(pasta_saida)
                break
        self._rodape("↗ " + msg + f"  (resultado em: {pasta_saida})", 9000)

    def _tratar_arquivos_soltos(self, caminhos):
        caminhos = [p for p in caminhos if os.path.exists(p)]
        if not caminhos:
            return
        exts = {os.path.splitext(p)[1].lower() for p in caminhos if os.path.isfile(p)}
        compat = [a for a in self._alvos_para_arrastar()
                  if all(e in getattr(a[3], "EXTS_ACEITAS", (".pdf",)) for e in exts)]
        if not compat:
            messagebox.showinfo("Arrastar arquivos", "Nenhuma ferramenta aceita esse tipo de arquivo "
                                f"({', '.join(sorted(exts)) or 'pasta'}). Use PDF, Word (.docx), Excel (.xlsx) ou imagem (JPG/PNG).")
            return
        compat.sort(key=lambda a: 0 if "Editar PDF" in a[0] else 1)        # o editor visual é a sugestão padrão
        if not getattr(self, "_ultimo_drop", None):
            self._ultimo_drop = compat[0][0]
        escolhido = self._perguntar_ferramenta(caminhos, compat)
        if not escolhido:
            return
        _rotulo, chave, aba, inst = escolhido
        self._ultimo_drop = _rotulo
        self.mostrar(chave)
        if isinstance(aba, AbaGrupo):
            aba.nb.select(inst)
        try:
            msg = inst.receber_arquivos(caminhos)
        except Exception as e:
            messagebox.showerror("Arrastar arquivos", f"Não consegui usar os arquivos:\n{e}")
            return
        self._rodape("📥 " + msg, 7000)

    def _abrir_argumentos(self, caminhos):
        """PDFs/imagens recebidos ao abrir o programa: vão direto para o Editar PDF (visual)."""
        try:
            self.mostrar("aba8")
            self.aba8.receber_arquivos(caminhos)
        except Exception as e:
            messagebox.showerror("Abrir arquivo", f"Não consegui abrir o arquivo:\n{e}")

    def _perguntar_ferramenta(self, caminhos, compat, titulo="Arrastar arquivos — onde usar?"):
        """Janelinha: em qual ferramenta usar o(s) arquivo(s) arrastado(s)?"""
        win = tk.Toplevel(self)
        win.title(titulo)
        win.geometry(f"{esc(560)}x{esc(520)}")
        win.transient(self)
        n = len(caminhos)
        nomes = ", ".join(os.path.basename(p.rstrip("/\\")) or p for p in caminhos[:3]) + (f" … (+{n - 3})" if n > 3 else "")
        ttk.Label(win, text=f"{n} item(ns): {nomes}", wraplength=esc(520), justify="left").pack(anchor="w", padx=14, pady=(12, 2))
        ttk.Label(win, text="Em qual ferramenta (e sub-aba) você quer usar? (duplo clique ou Enter)", style="Suave.TLabel").pack(
            anchor="w", padx=14, pady=(0, 6))
        corpo = ttk.Frame(win)
        corpo.pack(fill="both", expand=True, padx=14)
        lb = tk.Listbox(corpo, activestyle="dotbox", font=(FONTE, 10), exportselection=False)
        sb = ttk.Scrollbar(corpo, orient="vertical", command=lb.yview)
        lb.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        lb.pack(side="left", fill="both", expand=True)
        for a in compat:
            lb.insert("end", "   " + a[0])
        inicio = next((i for i, a in enumerate(compat) if a[0] == getattr(self, "_ultimo_drop", None)), 0)
        lb.selection_set(inicio)
        lb.see(inicio)
        lb.focus_set()
        resultado = {"v": None}

        def usar(_e=None):
            sel = lb.curselection()
            if sel:
                resultado["v"] = compat[sel[0]]
            win.destroy()

        rod = ttk.Frame(win)
        rod.pack(fill="x", padx=14, pady=10)
        ttk.Button(rod, text="Usar nesta ferramenta", command=usar).pack(side="right")
        ttk.Button(rod, text="Cancelar", command=win.destroy).pack(side="right", padx=6)
        lb.bind("<Double-Button-1>", usar)
        win.bind("<Return>", usar)
        win.bind("<Escape>", lambda e: win.destroy())
        win.grab_set()
        win.wait_window()
        return resultado["v"]

    # ── instancia as ferramentas ─────────────────────────────────────────────
    def _criar_abas(self):
        c = self.config_data
        a, p = self.area, self.var_planilha_global
        self.aba2  = AbaGrupo(a, [("Em sequência", "aba2", AbaJuntar),
                                  ("Intercalar (frente e verso)", "aba9", AbaIntercalarPDFs)],
                              c.get("aba2", {}), legado=c)
        self.aba8  = MesaVisual(a, c.get("aba8", {}), p)
        self.aba24 = AbaGrupo(a, [("Numerar folhas", "aba24", AbaNumerarFolhas),
                                  ("Reduzir / Dividir", "aba25", AbaReduzirDividir),
                                  ("OCR", "aba26", AbaOcrPesquisavel),
                                  ("Endireitar", "aba27", AbaEndireitarGirar),
                                  ("Págs./folha", "aba28", AbaLayoutFolha),
                                  ("Bates", "aba50", AbaBates),
                                  ("Carimbo/Timbre", "aba51", AbaCarimbo),
                                  ("Higienizar", "aba52", AbaHigienizar),
                                  ("Blindar", "aba59", AbaBlindar)],
                              c.get("aba24", {}), legado=c)
        self.aba15 = AbaOcultarValores(a, c.get("aba15", {}))
        self.aba80 = AbaGrupo(a, [("Bloquear", "aba81", AbaBloquear),
                                  ("Desbloquear", "aba82", AbaDesbloquear)],
                              c.get("aba80", {}), legado=c)
        self.aba31 = AbaReceitas(a, c.get("aba31", {}))
        self.aba56 = AbaGrupo(a, [("Separar por QR", "aba54", AbaSepararQR),
                                  ("Limpar scans", "aba55", AbaLimparScans),
                                  ("Pasta vigiada", "aba53", lambda master, cfg: AbaPastaVigiada(master, cfg, lambda: self.aba31.receitas))],
                              c.get("aba56", {}), legado=c)
        self.aba23 = AbaGrupo(a, [("Para PDF", "aba23", AbaImagensParaPDF),
                                  ("De PDF", "aba35", AbaPDFParaOutros)],
                              c.get("aba23", {}), legado=c)
        self.aba11 = AbaGrupo(a, [("Por nome ou texto", "aba11", AbaBuscarNomePaginas),
                                  ("Índice de pastas (rápida)", "aba58", AbaIndice)],
                              c.get("aba11", {}), legado=c)
        self.aba60 = AbaGrupo(a, [("Preencher", "aba60", AbaPreencherForm),
                                  ("Achatar", "aba61", AbaAchatar)],
                              c.get("aba60", {}), legado=c)
        self.aba62 = AbaComparar(a, c.get("aba62", {}))
        self.aba3  = AbaGrupo(a, [("Pelo conteúdo (OCR)", "aba3", lambda master, cfg: AbaRenomearRE(master, cfg, p)),
                                  ("Corrigir nomes", "aba4", lambda master, cfg: AbaRenomearCorrige(master, cfg, p)),
                                  ("Com sufixos", "aba7", lambda master, cfg: AbaRenomeia(master, cfg, p)),
                                  ("Trocar sufixo", "aba21", lambda master, cfg: AbaTrocarSufixo(master, cfg, p)),
                                  ("Pelo título", "aba57", AbaRenomearTitulo)],
                              c.get("aba3", {}), legado=c)
        self.aba20 = AbaGrupo(a, [("Dos nomes dos arquivos", "aba20", AbaListarREs),
                                  ("Do conteúdo do PDF", "aba32", lambda master, cfg: AbaREsDoPDF(master, cfg, p))],
                              c.get("aba20", {}), legado=c)
        self.aba70 = AbaGrupo(a, [("Classificar", "aba70", AbaClassificar),
                                  ("Treinar", "aba71", AbaTreinar),
                                  ("Memória", "aba72", AbaMemoria)],
                              c.get("aba70", {}), legado=c)
        self.aba5  = AbaEnviarPastas(a, c.get("aba5", {}), p)
        self.aba40 = AbaCriarPastas(a, c.get("aba40", {}), p)
        self.aba90 = AbaIA(a, c.get("aba90", {}), self)

        self.aba8.destinos_envio = self._enviar_da_mesa            # botão “↗ Enviar para…” da mesa
        self.abas = {}
        self._meta = {}
        for _cat, itens in self.MENU:
            for chave, rotulo, icone, desc in itens:
                aba = getattr(self, chave)
                self.abas[chave] = aba
                self._meta[chave] = (rotulo, icone, desc)
                btn = getattr(aba, "btn_executar", None)
                if btn is not None:
                    try:
                        btn.configure(style="Accent.TButton")
                    except Exception:
                        pass

    # ── menu lateral ─────────────────────────────────────────────────────────
    def _montar_menu(self):
        for w in self.menu_frame.winfo_children():
            w.destroy()
        self._nav_itens.clear()
        consulta = self.var_busca_menu.get().strip() if not self._nav_oculta else ""

        if self._nav_oculta:
            for i, (cat, itens) in enumerate(self.MENU):
                if i:
                    tk.Frame(self.menu_frame, bg=COR_NAV_TITULO, height=1).pack(fill="x", padx=12, pady=(6, 4))
                for chave, rotulo, icone, _desc in itens:
                    self._criar_item_menu(chave, rotulo, icone)
        elif consulta:
            self._montar_resultados_busca(consulta)
        else:
            for cat, itens in self.MENU:
                recolhida = cat in self._recolhidas
                seta = "▸" if recolhida else "▾"
                cab = tk.Label(self.menu_frame, text=f"{seta}  {cat}", bg=COR_NAV, fg=COR_NAV_TITULO,
                               font=(FONTE, 8, "bold"), anchor="w", cursor="hand2", pady=0)
                img = vc.icone(cab, "chevron_right" if recolhida else "chevron_down", COR_NAV_TITULO, esc(12))
                if img is not None:
                    cab.configure(image=img, compound="left", text=" " + cat)
                cab.pack(fill="x", padx=esc(12), pady=(esc(6), esc(2)))
                cab.bind("<Button-1>", lambda e, c=cat: self._alternar_categoria(c))
                if recolhida:
                    continue
                for chave, rotulo, icone, _desc in itens:
                    self._criar_item_menu(chave, rotulo, icone)
        self._destacar_ativa()

    def _rotulo_alvo(self, chave, sub):
        """'Preparar para protocolo  ▸  Reduzir / Dividir por MB' (ou só o nome da ferramenta)."""
        rotulo, icone, _desc = self._meta[chave]
        aba = self.abas[chave]
        if sub is not None and isinstance(aba, AbaGrupo) and sub < len(aba.partes):
            return icone, rotulo, aba.nb.tab(aba.partes[sub][1], "text").strip()
        return icone, rotulo, ""

    def _montar_resultados_busca(self, consulta):
        """Busca por descrição (offline): "quero diminuir o pdf para o tribunal" → as melhores ferramentas e sub-abas,
        com o motivo. Se a frase não combinar com nada, cai na busca antiga por palavras do nome/descrição."""
        achados = [r for r in buscar_intencao(consulta, 4) if r["chave"] in self.abas]
        self._resultados_busca = [(r["chave"], r["sub"]) for r in achados]
        if not achados:
            antigos = []
            for cat, itens in self.MENU:
                for chave, rotulo, icone, desc in itens:
                    pts = pontuar_ferramenta(consulta, rotulo, desc, cat, PALAVRAS_CHAVE.get(chave, ""))
                    if pts > 0:
                        antigos.append((pts, chave))
            antigos.sort(key=lambda r: -r[0])
            achados = [{"chave": ch, "sub": None, "motivo": ""} for _p, ch in antigos[:4]]
            self._resultados_busca = [(r["chave"], None) for r in achados]
        if not achados:
            tk.Label(self.menu_frame, text="Não achei uma ferramenta para isso.\nTente descrever de outro jeito\n(ex.: “juntar vários pdfs”,\n“diminuir o tamanho do arquivo”).",
                     bg=COR_NAV, fg=COR_NAV_TITULO, font=(FONTE, 9, "italic"), justify="left").pack(padx=14, pady=20)
            return
        for i, r in enumerate(achados):
            cabeca = "★  MELHOR OPÇÃO" if i == 0 else ("OUTRAS OPÇÕES" if i == 1 else "")
            if cabeca:
                tk.Label(self.menu_frame, text=cabeca, bg=COR_NAV, fg=COR_NAV_TITULO, font=(FONTE, 8, "bold"),
                         anchor="w").pack(fill="x", padx=14, pady=(10, 2))
            icone, rotulo, subrotulo = self._rotulo_alvo(r["chave"], r["sub"])
            self._criar_item_resultado(r["chave"], r["sub"], icone, rotulo, subrotulo, r.get("motivo", ""))

    def _criar_item_resultado(self, chave, sub, icone, rotulo, subrotulo, motivo):
        extras = ([("▸ " + subrotulo, "sub")] if subrotulo else []) + ([(f"“{motivo}”", "motivo")] if motivo else [])
        item = vc.ItemMenu(self.menu_frame, rotulo, vc.ICONES_MENU.get(chave), icone, PALETA, esc, FONTE, extras=extras, negrito=True)
        item.pack(fill="x", padx=esc(8), pady=1)
        chave_item = f"{chave}#{sub}"
        item.bind("<Button-1>", lambda e, k=chave, s=sub: self._abrir_alvo(k, s))
        item.bind("<Enter>", lambda e, k=chave_item: self._hover(k, True), add="+")
        item.bind("<Leave>", lambda e, k=chave_item: self._hover(k, False), add="+")
        self._nav_itens[chave_item] = (item,)

    def _abrir_alvo(self, chave, sub=None):
        """Abre a ferramenta e, se for um grupo, a sub-aba escolhida."""
        self.mostrar(chave)
        aba = self.abas.get(chave)
        if sub is not None and isinstance(aba, AbaGrupo) and sub < len(aba.partes):
            aba.nb.select(aba.partes[sub][1])

    def _criar_item_menu(self, chave, rotulo, icone):
        rec = self._nav_oculta                                  # menu recolhido: só o ícone (o nome aparece como dica)
        item = vc.ItemMenu(self.menu_frame, rotulo, vc.ICONES_MENU.get(chave), icone, PALETA, esc, FONTE, recolhido=rec)
        item.pack(fill="x", padx=esc(4) if rec else esc(8), pady=0)
        item.bind("<Button-1>", lambda e, k=chave: self._clique_menu(e, k))
        item.bind("<Enter>", lambda e, k=chave: self._hover(k, True), add="+")
        item.bind("<Leave>", lambda e, k=chave: self._hover(k, False), add="+")
        if rec:
            self._dica_nav(item, rotulo)                       # depois dos outros: a dica se soma ao destaque
        self._nav_itens[chave] = (item,)

    def _hover(self, chave, entrou):
        if chave in self._nav_itens:
            self._nav_itens[chave][0].estado(passando=entrou)

    def _destacar_ativa(self):
        for chave, (item,) in self._nav_itens.items():
            item.estado(ativo=chave == self._ativa)

    def _alternar_categoria(self, cat):
        if cat in self._recolhidas:
            self._recolhidas.discard(cat)
        else:
            self._recolhidas.add(cat)
        self._montar_menu()

    def _abrir_primeiro_resultado(self, _e=None):
        consulta = self.var_busca_menu.get().strip()
        res = getattr(self, "_resultados_busca", [])
        if consulta and res:
            self._abrir_alvo(*res[0])
        elif consulta:
            self._anotar_busca_sem_resposta(consulta)
        elif self._nav_itens:
            self.mostrar(next(iter(self._nav_itens)))

    def _anotar_busca_sem_resposta(self, consulta):
        """Guarda (só neste computador) o que a pessoa pediu e não foi entendido, para melhorarmos o catálogo."""
        try:
            pasta = os.path.join(PASTA_PROGRAMA, "logs")
            os.makedirs(pasta, exist_ok=True)
            with open(os.path.join(pasta, "buscas_sem_resposta.txt"), "a", encoding="utf-8") as f:
                f.write(time.strftime("%Y-%m-%d %H:%M") + "\t" + consulta + "\n")
        except Exception:
            pass

    # ── troca de ferramenta ──────────────────────────────────────────────────
    def mostrar(self, chave):
        if chave not in self.abas:
            return
        if self._ativa and self._ativa in self.abas:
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
            self.lbl_planilha_ok.config(text="sem cadastro (opcional)", foreground=COR_AVISO)
        elif os.path.isfile(caminho):
            try:
                n = len(caminhos.carregar_cadastro(caminho))
                self.lbl_planilha_ok.config(text=f"✔ {n} pessoa(s) no cadastro", foreground=COR_OK)
            except Exception:
                self.lbl_planilha_ok.config(text="⚠ colunas não reconhecidas: use ⚙ Formato do cadastro", foreground=COR_AVISO)
        else:
            self.lbl_planilha_ok.config(text="❌ arquivo não encontrado", foreground=COR_ERRO)

    # ── configurações ────────────────────────────────────────────────────────
    def salvar_todas_configuracoes(self):
        dados = {
            "planilha_funcionarios": self.var_planilha_global.get(),
            "ultima_ferramenta": self._ativa,
            "categorias_recolhidas": sorted(self._recolhidas),
            "como_usar_aberto": self._como_aberto,
            "geometria": (self.config_data.get("geometria", "1180x800") if self.state() == "zoomed"
                          else f"{self.winfo_width()}x{self.winfo_height()}"),
            "maximizada": self.state() == "zoomed",
            "topo_oculto": bool(getattr(self, "_topo_oculto", False)),
            "nav_oculta": bool(getattr(self, "_nav_oculta", False)),
        }
        for chave, aba in self.abas.items():
            try:
                dados[chave] = aba.obter_config()
            except Exception as e:
                print(f"Erro ao coletar configuração de {chave}: {e}")
                dados[chave] = self.config_data.get(chave, {})
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(dados, f, indent=4, ensure_ascii=False)
        except Exception as e:
            print(f"Erro ao salvar configurações no JSON: {e}")
            return False
        return True

    def carregar_config(self) -> dict:
        semear_config(CONFIG_FILE)
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception as e:
                print(f"Erro ao carregar configurações do JSON: {e}")
                return {}
        return {}

    def _atualizar_rodape(self):
        """Mostra a faixa do rodapé só se houver aviso ou nova versão."""
        tem = bool(self.lbl_rodape.cget("text")) or bool(self.lbl_atualizacao.cget("text"))
        visivel = bool(self._frame_rodape.winfo_manager())
        if tem and not visivel:
            self._frame_rodape.pack(side="bottom", fill="x", padx=16, pady=(2, 6), before=self.area)
        elif not tem and visivel:
            self._frame_rodape.pack_forget()

    def _rodape(self, texto, ms=5000):
        """Aviso curto no rodapé (some sozinho depois de `ms`)."""
        self.lbl_rodape.config(text=texto)
        self._atualizar_rodape()
        if getattr(self, "_job_rodape", None):
            try:
                self.after_cancel(self._job_rodape)
            except Exception:
                pass

        def _limpar():
            self._job_rodape = None
            self.lbl_rodape.config(text="")
            self._atualizar_rodape()
        self._job_rodape = self.after(ms, _limpar)

    def btn_salvar_clicado(self):
        if self.salvar_todas_configuracoes():
            self._rodape(f"✔ Configurações salvas às {time.strftime('%H:%M:%S')}.", 4000)
        else:
            messagebox.showerror("Erro", "Não foi possível gravar o CONFIGURACAO.json.")

    def ao_fechar(self):
        self.salvar_todas_configuracoes()
        self.destroy()




# ── arrastar e soltar: ajustes por ferramenta ──
AbaJuntar.MULTI_ARQUIVOS = True

AbaIntercalarPDFs.MULTI_ARQUIVOS = True

AbaImagensParaPDF.MULTI_ARQUIVOS = True

AbaImagensParaPDF.EXTS_ACEITAS = AbaImagensParaPDF.EXTS

AbaRenomeia.EXTS_ACEITAS = (".pdf", ".jpg", ".jpeg", ".png")

AbaTrocarSufixo._apos_receber = lambda self: self._carregar()


def main():
    import sys
    app = CentralPDFApp()
    args = [a for a in sys.argv[1:] if a and os.path.exists(a)]
    if args:                                    # "Abrir no Central PDF" (botão direito) ou arrastar o PDF no atalho
        app.after(600, lambda: app._abrir_argumentos(args))
    app.mainloop()
