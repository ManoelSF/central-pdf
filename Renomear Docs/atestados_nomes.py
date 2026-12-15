# -*- coding: utf-8 -*-
"""
atestados_nomes.py — a "inteligência" de nomes e tipos do Renomear Docs (sem tela, fácil de testar).

1) ROTULOS: palavras que costumam vir antes do nome no documento ("Paciente:", "Nome:", "Pessoa:", "Name:"…).
2) NOMES COMUNS: lista de primeiros nomes e sobrenomes comuns (com as variações de grafia: SOUZA/SOUSA, JOSE/JOZE,
   STEPHANIE/STEFANI…). Serve para achar o nome no texto MESMO SEM planilha.
3) REGRAS DOS TIPOS: "Atestado or Medico", "Declaracao and (Comparecimento or Acompanhante)", "Atestado and not Odontologico".
   Escolhe o tipo de documento (sufixo) sozinho, mas a pessoa ainda pode trocar à mão.
"""
import re
import unicodedata


def normalizar(texto: str) -> str:
    """MAIÚSCULAS e sem acentos."""
    if not texto:
        return ""
    t = unicodedata.normalize("NFKD", texto.upper())
    return "".join(c for c in t if not unicodedata.combining(c))


# ══════════════════════════════════════════════════════════════════════════════
#  1) Rótulos que antecedem o nome
# ══════════════════════════════════════════════════════════════════════════════
ROTULOS_PADRAO = [
    "Nome completo", "Nome do paciente", "Nome da paciente", "Nome do funcionário", "Nome do colaborador",
    "Nome do beneficiário", "Nome", "Paciente", "Pessoa", "Name", "Patient name", "Patient", "Full name",
    "Funcionário", "Colaborador", "Empregado", "Beneficiário", "Segurado", "Requerente", "Interessado", "Titular",
    "Cliente", "Aluno", "Sr(a)", "Sr.", "Sra.", "Senhor", "Senhora",
]
# frases em que o nome vem logo depois, sem dois-pontos ("Atesto que o Sr. João Silva…")
FRASES_PADRAO = ["Atesto que", "Declaro que", "Certifico que", "Atestamos que", "Declaramos que", "Informo que"]

# onde o nome "termina"
_PARADA = (
    r"CPF|DATA|IDADE|SEXO|\bRG\b|NASCIMENTO|NASC|ATESTADO|DECLARA(?:C|Ç)AO|DECLARO|ATESTO|CERTIFICO|MEMED|ENDERE(?:C|Ç)O|"
    r"TELEFONE|FONE|CELULAR|E-?MAIL|TOKEN|ASSINADO|CRM|CID|CONV[EÊ]NIO|MATR[IÍ]CULA|CARGO|SUPERIOR|[AÁ]REA|N[IÍ]VEL|"
    r"FUN(?:C|Ç)[AÃ]O|SETOR|DEPARTAMENTO|EMPRESA|UNIDADE|AVALIADOR|AVALIADO|COMPET[EÊ]NCIA|ESTEVE|COMPARECEU|NECESSITA|"
    r"DEVE|FOI|ESTA|EST[AÁ]|PRECISA|PRECISOU|NO DIA|HOJE|RESIDENTE|PORTADOR|PORTADORA|INSCRIT[OA]|NASCID[OA]|"
    r"QUE|PARA|PELO|PELA|CONSULTA|ATENDIMENTO|AFASTAD[OA]|DIAS?|HORAS?|DOCUMENTO|REGISTRO|PRONTU[AÁ]RIO|SERVI[CÇ]O|"
    r"M[EÉ]DICO|M[EÉ]DICA|CL[IÍ]NICA|HOSPITAL"
)
_RX_PARADA = re.compile(r"(?<![A-ZÀ-Üa-zà-ü])(?:" + _PARADA + r")(?![A-ZÀ-Üa-zà-ü])", re.IGNORECASE)

# palavras que nunca fazem parte de um nome de pessoa
NAO_NOME = set(normalizar(p) for p in """
ATESTADO DECLARACAO MEDICO MEDICA CLINICA HOSPITAL PACIENTE NOME DATA CRM CPF RG DR DRA DOUTOR DOUTORA CID DIAS DIA
SAUDE CENTRO UNIDADE PREFEITURA MUNICIPAL SECRETARIA ESTADO ESTADUAL FEDERAL BRASIL REPUBLICA ENDERECO TELEFONE EMAIL
ASSINATURA ASSINADO CARIMBO DOCUMENTO COMPARECIMENTO ACOMPANHANTE PRONTUARIO CONSULTA ATENDIMENTO PRONTO SOCORRO
CIRURGIAO DENTISTA ODONTOLOGIA ODONTOLOGICO ESPECIALISTA ESPECIALIDADE REGISTRO CONSELHO REGIONAL MEDICINA PSICOLOGO
FISIOTERAPEUTA ENFERMEIRO ENFERMEIRA LAUDO RECEITA RECEITUARIO RELATORIO FINS DEVIDOS PARA QUE INFORMO ATESTO DECLARO
CERTIFICO PRESENTE SAO SANTA NOSSA SR SRA SRTA SENHOR SENHORA ATESTAMOS DECLARAMOS HORARIO PERIODO DESDE ATE HORAS LOCAL CIDADE RUA AVENIDA BAIRRO CEP NUMERO
EMPRESA FUNCIONARIO COLABORADOR EMPREGADO CARGO SETOR AREA NIVEL TEL CEL FONE ANO MES FOLHA PAGINA VIA COPIA
""".split())

_CONECT = {"DE", "DA", "DO", "DAS", "DOS", "E"}


def _rx_rotulos(rotulos):
    pecas = []
    for r in sorted({normalizar(x).strip() for x in rotulos if x and x.strip()}, key=len, reverse=True):
        p = re.escape(r).replace(r"\ ", r"\s+").replace(r"\(A\)", r"\s*\(?A\)?").replace(r"\.", r"\.?")
        pecas.append(p)
    if not pecas:
        return None
    return re.compile(r"(?<![A-Z0-9])(?:" + "|".join(pecas) + r")(?![A-Z0-9])")


def _limpar_candidato(bruto: str) -> str:
    """Corta o texto lido depois do rótulo no primeiro 'fim de nome' e confere se parece um nome."""
    t = bruto.strip(" \t:-–—_.")
    t = re.sub(r"^(?:O|A|SR|SRA|SR\(A\)|SENHOR|SENHORA|DR|DRA)\.?\s+", "", t, flags=re.IGNORECASE) if re.match(
        r"^(?:O|A|SR|SRA|SR\(A\)|SENHOR|SENHORA)\.?\s+[A-ZÀ-Ü]", t, flags=re.IGNORECASE) else t
    m = _RX_PARADA.search(t)
    if m:
        t = t[:m.start()]
    t = re.split(r"[,;:()\[\]/\\|_]|\d|\s{3,}|\s-\s", t)[0]
    t = re.sub(r"[^A-Za-zÀ-ÿ'’\.\s-]", " ", t)
    t = re.sub(r"\s+", " ", t).strip(" .-'’")
    palavras = t.split()
    while palavras and normalizar(palavras[-1]) in _CONECT:
        palavras.pop()
    if not (1 <= len(palavras) <= 7):
        return ""
    if normalizar(palavras[0]) in _CONECT:
        return ""
    sem = [normalizar(p).strip(".") for p in palavras]
    if any(p in NAO_NOME for p in sem):
        return ""
    if all(len(p) <= 1 for p in sem):
        return ""
    return " ".join(palavras)


def candidatos_rotulados(texto: str, rotulos=None, frases=None):
    """Nomes que aparecem logo depois de um rótulo (ex.: 'Paciente: Maria Souza'). → lista (sem repetir, na ordem do texto)."""
    if not texto:
        return []
    rx = _rx_rotulos(rotulos if rotulos is not None else ROTULOS_PADRAO)
    rxf = _rx_rotulos(frases if frases is not None else FRASES_PADRAO)
    linhas = [l for l in re.split(r"[\r\n]+", texto)]
    achados = []
    for i, linha in enumerate(linhas):
        norm = normalizar(linha)
        if len(norm) != len(linha):               # normalizar pode mudar o tamanho (ex.: ß); nesse caso trabalha na versão normal
            linha = norm
        for rgx, eh_frase in ((rx, False), (rxf, True)):
            if rgx is None:
                continue
            for m in rgx.finditer(norm):
                antes = norm[max(0, m.start() - 16):m.start()]
                if re.search(r"\b(?:DR|DRA|MEDICO|MEDICA|MAE|PAI|EMPRESA|CLINICA|HOSPITAL|RESPONSAVEL|PROFISSIONAL)\b", antes):
                    continue
                resto = linha[m.end():]
                if not resto.strip(" :-–.") and i + 1 < len(linhas):        # o nome está na linha de baixo
                    resto = linhas[i + 1]
                cand = _limpar_candidato(resto)
                if not cand:
                    continue
                if eh_frase and not all(p[:1].isupper() or normalizar(p) in _CONECT for p in cand.split()):
                    continue
                if cand not in achados:
                    achados.append(cand)
    return achados


# ══════════════════════════════════════════════════════════════════════════════
#  2) Nomes e sobrenomes comuns
# ══════════════════════════════════════════════════════════════════════════════
def chave_fonetica(palavra: str) -> str:
    """Forma 'sem variações de grafia': SOUZA = SOUSA, STEPHANIE = STEFANI, JOSÉ = JOZE, WILLIAN = VILIAN…"""
    p = normalizar(palavra)
    p = re.sub(r"[^A-Z]", "", p)
    p = p.replace("PH", "F").replace("TH", "T").replace("CH", "X").replace("SH", "X")
    p = p.replace("Y", "I").replace("W", "V").replace("K", "C").replace("Z", "S").replace("Ç", "S")
    p = re.sub(r"^H", "", p)
    p = re.sub(r"(.)\1+", r"\1", p)
    return p


_PRIMEIROS_TXT = """
MARIA ANA FRANCISCA ANTONIA ADRIANA JULIANA MARCIA FERNANDA PATRICIA ALINE SANDRA CAMILA AMANDA BRUNA JESSICA LETICIA JULIA
LUCIANA VANESSA MARIANA GABRIELA VIVIAN CRISTINA CLAUDIA SIMONE RENATA ROSANGELA ELIANE SONIA TEREZA TEREZINHA RITA ROSA LUCIA
HELENA BEATRIZ LARISSA RAFAELA NATALIA CARLA DEBORA TATIANA ANDREIA ANDREA BARBARA BIANCA CAROLINA DANIELA DENISE ELAINE
ELISANGELA FABIANA FLAVIA GISELE GLAUCIA IRENE ISABEL ISABELA IVONE JANAINA JOANA JOSEFA JOSIANE JUSSARA KATIA LAURA LIDIA
LUANA LUIZA MARGARIDA MARLENE MICHELE MONICA NADIA NEIDE NILZA PAULA PRISCILA RAQUEL REGINA ROBERTA ROSANA ROSELI SABRINA
SAMARA SHEILA SILVIA SUELI SUZANA TAIS THAIS VALERIA VERA VILMA VITORIA YASMIN ALICE AGATHA ALANA ALESSANDRA ALZIRA AMELIA
ANGELA APARECIDA AURORA BENEDITA CELIA CLARA CLEIDE CONCEICAO CRISLAINE DAIANE DAIANA DALVA DANIELE EDNA ELENA ELIZABETH ELZA
EMANUELE EMANUELLY EMILY ERIKA EVA FATIMA FELIPA GEOVANA GILDA GRAZIELA HELOISA INES IRACEMA IRIS ISADORA IVANETE JACQUELINE
JENIFER JENNIFER JOSELIA KAREN KELLY LEILA LENI LIGIA LILIAN LIVIA LORENA LUCIENE LUCILENE LUCIMARA MAIARA MARILENE MARINA
MARISA MARLI MAYARA MELISSA MIRIAM MIRELLA NAIARA NATHALIA NAYARA NEUSA NOEMI OLGA PALOMA PAMELA RAFAELLA REBECA ROSEMEIRE
ROSILENE RUTH SARA SELMA SOLANGE STEFANI STEPHANIE TALITA TANIA THAYNA VALDIRENE VALENTINA VANDA VERONICA VIVIANE WANDA YARA
ZILDA ZULEIDE ADELIA ADELINA ALCIONE ALDA ALEXANDRA ALINE ALMERINDA ANAILDE ANGELICA ANITA ANTONIETA ARLETE AUREA BERENICE
BETANIA BRENDA BRUNELA CARMEM CARMEN CARINA CASSIA CATARINA CECILIA CELESTE CELINA CHRISTIANE CIDA CINTIA CIRLENE CLEUSA
CLEONICE CLOTILDE CRISLENE DAMIANA DANIELLE DEISE DEJANIRA DILMA DINALVA DIRCE DOMINGAS DORALICE EDILEUSA EDILENE EDINEIA
EDUARDA ELIANA ELIDA ELISABETE ELISETE ELOISA ELOISE EMILIA ERICA ESTER ESTELA EUNICE EVELYN FERNANDINA FILOMENA FLORA FRANCINE
FRANCIELE FRANCIELLE GABRIELLE GENI GENILDA GEORGIA GERALDA GIOVANA GISLAINE GIZELE GLORIA GRACA GRACIELA GUILHERMINA HELIA
HILDA IARA IDALINA ILDA ILZA IMACULADA INGRID IOLANDA IRACI ISAURA ISMENIA IVETE IVANILDE IZABEL IZABELA JANETE JANICE JAQUELINE
JESSICA JOCELIA JOSEFINA JOVELINA JUCELIA JULIANE JULIETA JUSCELINA KELLEN KESIA LARA LAUDICEIA LAURINDA LAVINIA LEA LEANDRA
LEDA LENIRA LEONOR LETICIA LINDALVA LISANDRA LOURDES LUCELIA LUCIANE LUCINEIA LUISA LUZIA LUZIMAR MADALENA MAGDA MAIRA MALU
MANUELA MARCELA MARCELE MARCIANA MARGARETE MARIANGELA MARILDA MARILIA MARILUCE MARINALVA MARISTELA MARLUCIA MARTA MATILDE
MAURA MERCIA MERCEDES MICAELA MILENA MIRTES MONIQUE MYRIAN NADIR NAIR NARA NATACHA NATALINA NAZARE NELI NEUZA NICOLE NILDA
NILMA NIRCE NIVEA ODETE OLIVIA ORLANDA OSVALDINA OTILIA PAOLA PATRICIA PERPETUA PIEDADE POLIANA QUITERIA RAIMUNDA RAISSA RAMONA
REJANE RENILDA RHAYANE ROCIO ROMILDA ROSALIA ROSALINA ROSANGELA ROSILDA ROSIMEIRE ROSINEIA ROZANGELA SALETE SALMA SANDRELI
SELENE SERAFINA SHIRLEY SILMARA SILVANA SIRLEI SIRLENE SOFIA SOPHIA SORAIA SUELEN SUELLEN SUSANA TAMARA TAMIRES TATIANE TEREZINHA
THAIZA THALITA THAMIRES THAYS THAIANE TICIANA UBIRAJARA VALDETE VALDIRA VALQUIRIA VANIA VANUSA VERA VERENA VICENTINA VIRGINIA
VITORINA VIVIANA WALQUIRIA WILMA YASMINE YOHANA ZELIA ZENAIDE ZENILDA ZILA ZITA ZORAIDE
JOSE JOAO ANTONIO FRANCISCO CARLOS PAULO PEDRO LUCAS LUIZ LUIS MARCOS LUCIANO GABRIEL RAFAEL DANIEL MARCELO BRUNO EDUARDO
FELIPE FILIPE RODRIGO MANOEL MANUEL FERNANDO FABIO LEONARDO GUSTAVO ANDRE ALEXANDRE ANDERSON DIEGO THIAGO TIAGO VITOR VICTOR
RICARDO ROBERTO ROGERIO SERGIO SEBASTIAO VINICIUS WILLIAN WILLIAM WELLINGTON WAGNER VALDIR ADRIANO ADILSON ALAN ALBERTO ALEX
ALEXSANDRO ALISSON ALMIR AMARILDO ARTHUR ARTUR AUGUSTO BENEDITO BERNARDO CAIO CESAR CLAUDIO CLAUDEMIR CLEBER CLEITON CLEVERSON
CRISTIANO DAVI DAVID DENIS DIOGO DOUGLAS EDER EDGAR EDILSON EDMILSON EDSON ELIAS EMERSON ENZO ERICK EVERTON EZEQUIEL FABRICIO
FLAVIO GERALDO GILBERTO GILMAR GILSON GIOVANI GUILHERME HEITOR HELIO HENRIQUE HUGO IGOR ISAAC IVAN IVO JEFERSON JONATAS JORGE
JULIO KAUA KLEBER LEANDRO LEONEL LINCOLN LUCIO MARCIO MARIO MATEUS MATHEUS MAURICIO MAURO MIGUEL MURILO NELSON NICOLAS
OSVALDO OTAVIO PATRICK RAIMUNDO RAUL REINALDO RENAN RENATO RONALDO SAMUEL SANDRO SAULO SIDNEI SILVIO TADEU TARCISIO TOMAS
VAGNER VALTER VANDERLEI VICENTE WALTER WESLEY WILSON YURI ZACARIAS ABEL ABRAAO ADAO ADEMIR ADEMILSON ADEMAR ADEILTON ADEMILTON
AFONSO AGENOR AGNALDO AILTON AIRTON ALCIDES ALDO ALEXANDRO ALFREDO ALTAIR ALVARO AMADEU AMERICO ANANIAS ANDERSOM ANGELO ANISIO
ANSELMO ANTENOR ARI ARIOVALDO ARLINDO ARMANDO ARNALDO ARTUR ATILA AUREO AUGUSTO BALTAZAR BARTOLOMEU BENTO BENJAMIM BERNARDINO
BRAZ BRENO CACIO CAMILO CARLITO CARMELITO CELSO CEZAR CHARLES CICERO CIRO CLAUDINEI CLEBSON CLEMENTE CLODOALDO CLOVIS CONRADO
CORNELIO CRISTOVAO DALTON DAMIAO DANILO DARIO DAVID DECIO DEMETRIO DENILSON DERCIO DEUSDETE DIMAS DIONISIO DJALMA DOMINGOS
DONIZETE DORIVAL EBER EDEMILSON EDGARD EDIVALDO EDIMILSON EDMAR EDMUNDO EDNALDO EDNEI EDUARDO EDVALDO ELIEZER ELISEU ELTON
EMANUEL EMILIO ERALDO ERNESTO EUCLIDES EUDES EUGENIO EVANDRO EVARISTO FABIANO FAUSTO FELICIO FIDELIS FLORIANO FLORENCIO
FRANKLIN FREDERICO GABRIEL GALDINO GASPAR GENIVALDO GENTIL GERSON GERMANO GETULIO GIL GILDO GILVAN GIOVANNI GIVALDO GLEISON
GLAUCO GREGORIO HAMILTON HAROLDO HELDER HELENO HERBERT HERCULANO HERMES HILARIO HIPOLITO HORACIO HUMBERTO IBRAHIM IDALINO
INACIO ISMAEL ITALO IVANILDO IZAIAS JACKSON JACINTO JADER JAIME JAIR JAIRO JANIO JEAN JEREMIAS JEROME JESUS JOAQUIM JOEL
JOELSON JONAS JONATHAN JORDAO JOSUE JUAREZ JUDSON JUNIOR JURANDIR JUSCELINO JUSTINO LAERTE LAZARO LEO LEOPOLDO LEVI LINDOMAR
LOURIVAL LUCIVALDO LUIZ MACIEL MAICON MAIKON MARCEL MARCILIO MARCIANO MARCOLINO MARLON MARTINHO MAXIMILIANO MAXWELL MICHAEL
MICHEL MILTON MOACIR MOISES NATAN NATANAEL NEI NEILTON NELIO NEWTON NILO NILSON NILTON NORBERTO OCTAVIO ODAIR OLAVO OLIVEIRO
OMAR ORLANDO OSCAR OSMAR OSORIO OSVALDINO OTONIEL OTTO PABLO PASCOAL PAULINO PLINIO POMPEU QUINTINO RAFAELLO RAMIRO RAMON
REGINALDO RENALDO RICHARD RIVALDO ROBSON RODOLFO ROMEU ROMULO RONALD RONEI RONIE ROQUE ROSIVALDO RUBENS RUI RUY SABINO SALVADOR
SANDOVAL SATURNINO SEVERINO SIDNEY SILAS SILVANO SIMAO SOLON STEFAN STEPHAN TALES TARCISO TEODORO TEOFILO THALES THEODORO TIMOTEO
TOBIAS UBIRATAN ULISSES VALDECIR VALDEMAR VALDEMIR VALDIR VALMIR VASCO VENANCIO VICTORINO VILMAR VINICIO VIRGILIO VITORINO
WALDEMAR WALDIR WALLACE WALLISON WANDERLEY WASHINGTON WELINGTON WELLINGTON WENDEL WENDELL WESLLEY WILLIANS WILSOM WINSTON
YAGO YAN YGOR ZENO ZE
"""
_SOBRENOMES_TXT = """
SILVA SANTOS OLIVEIRA SOUZA SOUSA RODRIGUES FERREIRA ALVES PEREIRA LIMA GOMES COSTA RIBEIRO MARTINS CARVALHO ALMEIDA LOPES
SOARES FERNANDES VIEIRA BARBOSA ROCHA DIAS NASCIMENTO ANDRADE MOREIRA NUNES MARQUES MACHADO MENDES FREITAS CARDOSO RAMOS
GONCALVES SANTANA TEIXEIRA ARAUJO CAVALCANTE MONTEIRO CAMPOS MORAES MELO MELLO AZEVEDO CASTRO CORREIA CORREA PINTO BATISTA
BORGES CUNHA MIRANDA PIRES REIS TAVARES SIQUEIRA MOURA BARROS DUARTE NOGUEIRA MORAIS FARIAS BRANDAO CRUZ COELHO CAMARGO
FONSECA PAIVA GUIMARAES LEITE MAIA MEDEIROS MENEZES MOTA NEVES PACHECO PAIXAO PEIXOTO PRADO QUEIROZ RAMALHO REZENDE SALES
SAMPAIO SANTIAGO SILVEIRA SIMOES TORRES VALENTE VARGAS VASCONCELOS VAZ VELOSO XAVIER ZANELLA ABREU AGUIAR ALBUQUERQUE
ALENCAR AMARAL AMORIM ANJOS ASSIS ASSUNCAO BARBOZA BARRETO BASTOS BEZERRA BISPO BORBA BRAGA BRITO BUENO CABRAL CAETANO
CALDAS CAMPELO CARNEIRO CHAVES CONCEICAO COUTO DAMASCENO DANTAS DELGADO DINIZ DOMINGUES ESPINDOLA ESTEVES FAGUNDES FALCAO
FARIA FIGUEIREDO FIGUEIRA FLORES FRANCA FRANCO FRAGA GALVAO GARCIA GASPAR GODOI GODINHO GUEDES GUERRA HENRIQUES JESUS JORDAO
LACERDA LANDIM LEAL LIMEIRA LINS LOBO LUZ MAGALHAES MALTA MARINHO MASCARENHAS MATOS MATTOS MORENO NEGRAO NERI NOBRE ORTIZ
PAES PALMEIRA PARENTE PENA PENHA PERES PIMENTA PIMENTEL PORTO PRATES RANGEL RESENDE RIOS ROMAO SALGADO SANCHES SANCHEZ
SEIXAS SERRA SERRANO SILVESTRE SOBRAL TENORIO TRINDADE VERAS VIANA VIDAL VILELA VITAL ZEFERINO LUCENA LIRA FONTES FREIRE
GAMA GUSMAO MACEDO MATIAS NETO NETTO FILHO JUNIOR SOBRINHO NEPOMUCENO ALCANTARA ALMEIDA AMBROSIO ANTUNES APARECIDO
ARANTES ARRUDA AVELAR AVILA BANDEIRA BARCELOS BARBIERI BELO BENEDITO BERNARDES BERTOLINI BIANCHI BONFIM BORGHI BOTELHO
BRANCO BRASIL BRUNO CAIXETA CALADO CALIXTO CAMILO CANDIDO CAPUTO CARLOS CARMO CARRARA CARRILHO CASSIANO CASTANHO CEZAR CHAGAS
CHAVEZ CIRINO COELHO COLOMBO CONTE CORDEIRO CORTEZ COSTALONGA CRISTO CRUZ CUSTODIO DAMASIO DELFINO DEMETRIO DOMINGOS
DONATO DORNELES DOURADO DRUMMOND DUTRA ELIAS EVANGELISTA FACCIN FAUSTINO FELIX FERRARI FERRAZ FIGUEROA FILIPE FIORI FLORENCIO
FOGACA FORTES FRANCISCO FRANCISCO FRANCA FREITAS FURTADO GALDINO GALLO GENTIL GIL GIORDANO GIROTTO GOIS GOMEZ GOUVEIA GRECO
GRILO HERMES HERNANDEZ HONORATO IGNACIO JACOB JANUARIO JARDIM JOAQUIM JORGE KOWALSKI LAGO LAURENTINO LAZARO LEMES LEONEL LEOPOLDO
LIBERATO LIMONGI LINHARES LOMBARDI LOUREIRO LUCAS LUIZ MACARIO MADEIRA MAGNO MANOEL MANSUR MARCHI MARCONDES MARIANO MARINS
MARTINEZ MASSARO MAURICIO MEIRA MELGACO MENDONCA MERCADO MESQUITA MIGUEL MILANI MONTEIRO MONTEZ MORAIS MORELLI MORETTI
MULLER NAKAMURA NAVARRO NERY NICACIO NOGUEIRA NORONHA NOVAES OLIVA ORLANDO OSORIO OTAVIANO PADILHA PAIAO PALMA PANTOJA
PARREIRA PASCOAL PASSOS PATRICIO PAULINO PAULO PEDROSO PEREZ PESSOA PETRY PICCOLI PINHEIRO PINHO PIRAJA POLETTO PONTES
PORTELA POSSAMAI QUADROS QUEIROS RAFAEL RAIMUNDO RAMALHO RAMIRES REINALDO RICARDO RIGO ROCHA RODRIGUEZ ROLIM ROMANO ROSA ROSARIO
ROSSI ROSSETTO SABINO SAMPAIO SANTORO SANTOS SATO SCHMIDT SEVERINO SIMAO SIMON SIMONI SOBRINHO SODRE SOUTO SPOSITO TAKAHASHI
TANAKA TAVARES TELES TELLES TOLEDO TOMAZ TORQUATO TOSTES TRAVASSOS TRINDADE URBANO VALADARES VALE VALENTIM VALERIO VASQUES
VENANCIO VENTURA VICENTE VICENTINI VIGGIANO VILAS VILLAR VITORINO WEBER YAMAMOTO ZAMBONI ZANETTI ZANINI ZERBINI ZIMMERMANN
"""


_SOBRENOMES_EXTRA_TXT = """
ABADE ABBADE ABDALA ABDALLA ABRANTES ABRAO ACCIOLY ACIOLI ACIOLY ADAMI ADORNO AFFONSO AFONSO AGOSTINHO AGUIRRE ALBANO
ALBERTI ALBINO ALCANTRA ALCARAZ ALDEIA ALEIXO ALFAIA ALFONSO ALMADA ALMENDRA ALMEIDA ALMIRANTE ALONSO ALTOE ALVARENGA ALVARES
ALVIM AMADO AMARANTE AMBROZIO AMENDOLA AMICO ANACLETO ANASTACIO ANDREOLI ANDRIOLI ANGELO ANGELIM ANGHEBEN ANSELMO ANTONELLI
ANTONIO ANTONINI APOLINARIO APOLONIO ARAGAO ARANHA ARAUJO ARCANJO ARCOVERDE ARGOLO ARIAS ARMANI ARMANDO ARNAUD AROUCA ARRUDA
ARTUSO ASCENCAO ASSAD ASSIS ATAIDE ATHAYDE AUGUSTO AURELIO AVELINO AVILA AYRES AZAMBUJA AZEVEDO AZZI BACELAR BADARO BAETA BAGGIO
BAIAO BAIA BALBINO BALDI BALDUINO BALTAR BANDEIRA BANHOS BAPTISTA BARATA BARBALHO BARBIERI BARCELLOS BARRA BARRETTO BARROCA
BARROSO BARTHOLO BASILIO BASSO BASTIAO BATALHA BAUER BECKER BEDIN BEHRENS BELEM BELTRAO BELTRAME BENATTI BENEDETTI BENEVIDES
BENTES BENTO BERALDO BERGAMO BERGER BERNAL BERNARDI BERNARDINO BERNARDO BERTI BERTOLDO BERTOLUCCI BESERRA BEZERRA BIANCO BIANCHINI
BICUDO BILAC BITENCOURT BITTENCOURT BLANCO BOAVENTURA BOECHAT BOFF BOLDRINI BOMFIM BONAFE BONATO BONFIM BONIFACIO BONILHA BONO
BORELLI BORGES BORIM BORSATO BOSCO BOTELHO BOTTA BOTURA BOURGUIGNON BRAGANCA BRANDAO BRAS BRASIL BRAZ BREDA BRESSAN BRIGIDO BRILHANTE
BRITTO BRIZOLA BROCHADO BRUM BRUNETTI BRUNHEIRA BRUSCHI BUARQUE BUCHELE BULHOES BURITI CABRERA CACAU CADORE CAIRES CALABRIA
CALAZANS CALDEIRA CALHEIROS CALIL CAMACHO CAMARA CAMBRAIA CAMELO CAMILLO CAMINHA CAMPANA CAMPELLO CAMPOLINA CAMPOS CAMPOY
CANAL CANDEIAS CANEDO CANELA CANHEDO CANTANHEDE CANTO CAPELA CAPISTRANO CARDIM CARDOZO CARDOSO CARLETTO CARLOTO CARMINATTI
CARNAUBA CARNEIRO CAROLINO CARONE CARPES CARRASCO CARREIRA CARREIRO CARRIJO CARTAXO CARUSO CARVALHEIRA CASAGRANDE CASARES CASCAES
CASEMIRO CASSANI CASSIMIRO CASTELO CASTILHO CASTRO CATAO CATARINO CAVALCANTI CAVALHEIRO CAVALLARI CAXIAS CAZAROTTO CECCON CECILIO
CERQUEIRA CERRI CERVEIRA CESARIO CHAGAS CHAIN CHAMA CHAVES CHIARELLI CHIAVENATO CHICO CHIEREGATTO CIPRIANO CITRO CLARO CLEMENTINO
CLEMENTE COBRA COCCO COELHO COIMBRA COLARES COLLARES COLOMBO COLUCCI COMIN COMPARATO CONCEICAO CONDE CONSTANTINO CONTI CONTRERAS
CORDEIRO CORIOLANO CORNELIO CORONEL CORREIA CORRER CORSO CORTE CORTES CORTEZ COSME COSTA COSTACURTA COTRIM COUTINHO COVAS CRESPO
CRIVELLI CRIVELARO CROCCO CRUZ CUBAS CUNHA CURI CURVELO CUSTODIA DAGOSTINO DALBEM DALLA DALMAZO DAMASCENO DAMIANI DAMICO DANIEL
DANTAS DARAUJO DAVILA DECASTRO DEL DELA DELFINO DELLA DELLAGNELLO DEMARCHI DENARDI DEOLINDA DEUS DIAMANTE DIAS DINIZ DIONISIO
DOMICIANO DOMINGO DONADIO DONATTI DONIZETTI DORIA DORNELLES DOSSANTOS DOURADO DUARTE DUMONT DUQUE DURAES DURAN DUTRA ECKERT EDUARDO
EGIDIO EHLERS ELIAS ELOI EMIDIO ENGEL ENRIQUE ERNESTO ESCOBAR ESPERANCA ESPINOSA ESPIRITO ESTEVAO ESTRELA EUGENIO EUSEBIO EVANGELISTA
EVARISTO FABRI FACHINI FAGUNDEZ FALCI FANTINI FARACO FARIAS FARINA FARO FARTO FAUSTO FAVARO FAZZIO FEIJO FEITOSA FELICIANO FELIPE
FELISBERTO FERNANDEZ FERRARA FERRAZ FERREIRA FERRETTI FERRO FERRONATO FIALHO FIGUEIRO FILGUEIRAS FILIPPI FINCO FIORAVANTE FIRMINO
FISCHER FLEURY FLORENCIO FLORENTINO FLORIANO FOGACA FOLHA FONTANA FORMIGA FORNARI FORTUNATO FRADE FRAGOSO FRANCA FRANCELINO
FRANCESCHI FRANCISCONI FRANKLIN FRANZONI FREIRE FRIAS FRITZ FRONER FRUTUOSO FUMIS FURLAN FURTADO GABRIEL GAGLIARDI GALHARDO
GALINDO GALLI GALVAN GAMBOA GANDRA GARBIN GARCEZ GARCIA GARDENAL GARRIDO GASPARI GATTO GAVA GEHRKE GEMAQUE GENARO GENTIL GERALDES
GERALDI GERMANO GHIRALDELLI GIACOMETTI GIANNINI GIL GILBERTO GIMENES GIMENEZ GINO GIOVANELLI GIRALDI GLORIA GOBBI GODOY GOLDONI
GOMIDE GONCALO GONCALVEZ GONDIM GONZAGA GONZALES GONZALEZ GORDO GOUVEA GOUVEIA GRACA GRANJA GRANZOTTO GRASSI GRILLO GRISOLIA
GROSSI GUALBERTO GUARNIERI GUEDES GUERREIRO GUIDA GUILHERME GUIMARAES GUINDASTE GUIRRO GUIZARDI GUTIERREZ HADDAD HAGE HAJJAR
HASSAN HEIDEN HEINZ HELENO HENRIQUE HERCULANO HERRERA HERZOG HIDALGO HILARIO HIROSE HOFFMANN HOLANDA HONORIO HORTA HOTTA HUBNER
IBANEZ IGNACIO IGREJA ILARIO IMAMURA INACIO INFANTE INOCENCIO ISHII ISIDORO ITO ITABORAI IWASAKI JABOUR JACINTO JACOMINI JAIME
JAMBEIRO JANUARIO JARA JARDIM JASMIM JEREMIAS JERONIMO JOAQUIM JORGE JOSE JUCA JULIAO JUNQUEIRA JUSTINO KAISER KATO KEHL KIMURA
KLEIN KOBAYASHI KOCH KRAUSE KRUGER KUHN LACERDA LADEIRA LAGE LAGOA LAMAS LAMEIRA LAMPERT LANGE LAPA LARA LAUREANO LAURINDO LAVRADOR
LAZZARINI LEAO LEBRE LEDO LEIRIA LEITAO LELIS LEMOS LENCASTRE LENZI LEONARDI LEONARDO LEOTE LESSA LETTIERI LIBANIO LICHT LIMEIRA
LINDOSO LINO LISBOA LISBOAS LITTLE LOBATO LODI LOMBA LONGO LOPEZ LORENZETTI LORENZO LOUREIRO LOURENCO LOUZADA LUCCHESI LUCENA
LUDOVICO LUGO LUIS LUNA LUSTOSA LUTZ MACARIO MACHADO MACIEL MADEIRA MADRUGA MAFRA MAGALHAES MAGRI MAIA MAIOLI MALAQUIAS MALHEIROS
MANFRE MANGABEIRA MANGUEIRA MANTOVANI MARAGNO MARANHAO MARCAL MARCELINO MARCHESAN MARCHETTI MARCHIORI MARCOLINO MARGARIDO MARIN
MARINI MARINHO MARIOTTI MARQUEZ MARTELLI MARTIN MARTINELLI MARTINHO MARTINI MARUJO MARZAGAO MASCARO MASCHIO MASSA MASSON MASTRANGELO
MATEUS MATHIAS MATIOLI MATSUDA MATSUMOTO MAURO MAZZA MAZZOLI MEDINA MEIRELES MELATO MELCHIOR MELO MENDONCA MENESES MENEZES MERCES
MESQUITA MESTRE MEYER MICHELETTI MICHELS MINATTI MINEIRO MIRA MIRANDOLA MISSIO MIYAMOTO MOCELIN MOLINA MOLLER MONCAO MONIZ
MONJARDIM MONTALVAO MONTANHA MONTE MONTEIRO MONTENEGRO MONTES MONTEZANO MORAIS MORAN MORANDINI MORATO MOREIRA MORELATO MORGADO
MORO MOROZ MOTTA MOURA MOURAO MULLER MUNHOZ MUNIZ MURTA NABUCO NACIF NAGANO NAKAGAWA NAKAJIMA NANTES NARDI NARDELLI NASSIF
NASCIMENTO NAVARRETE NAVES NEGREIROS NEGRI NEGRINI NEIVA NEMER NEUMANN NEVES NEWTON NICOLAU NICOLETTI NIEMEYER NINO NISHIMURA
NITERÓI NOBREGA NOGUEIRA NOLASCO NOVAIS NOVELLI NUNES OCAMPO OHARA OKADA OLIMPIO OLIVEIRA OLMOS ONOFRE OSHIRO OSORIO OTONI PACHECO
PADOVANI PADRAO PAGANI PAIM PAIVA PALHARES PALMEIRO PALOMO PAMPLONA PANCIERA PANIZZA PANTALEAO PAOLI PAOLUCCI PARAISO PARANHOS PARDINHO
PARENTE PARISI PARREIRAS PASSARELLI PASSOS PASTORE PATRICIO PAULA PAULINO PAVAN PAVANELLO PAZ PEDRA PEDRAZA PEDROSA PEDROZO PEGORARO PEIXE
PELEGRINI PELLEGRINI PELUSO PENTEADO PEREIRA PERFEITO PERIN PERONI PERROTA PESSANHA PESTANA PETERS PETRONILHO PEZZOTTI PIAZZA PICANCO
PICCININI PIEDADE PIERI PIERRE PIETRO PILAR PILLA PIMENTAO PINA PINEDA PINHEIRO PINTO PIO PIRES PISANI PITOMBO PIZZOL PLACIDO POLI POLICARPO
POLITO POMBO PONCE PONTE PONTES PORTES PORTILHO POSSIDONIO POUSA PRADO PRATA PRATI PRAZERES PRECIOSO PRESTES PRIMO PROENCA PROTASIO
PUGLIESE PUPO QUADROS QUARESMA QUEIROGA QUEIROZ QUINTAO QUINTELA QUINTINO RABELO RAMALHO RAMIRES RAMOS RANGEL RAPOSO RATTO REBELO REBOUCAS
RECH REGO REIMAO REINALDO RENNO RESENDE RETTO REZENDE RIBAS RIBEIRO RICCI RICHTER RIGHETTO RIO RISSO RITA RIVERA ROBALO ROBERTO ROBLES
ROCCO RODRIGO ROJAS ROLDAO ROMAGNOLI ROMANHOLI ROMEIRO ROMERO RONCHI RONDON ROQUE ROSADO ROSALES ROSARIO ROSATO ROSSO ROSSINI ROTH ROZA
RUBIO RUFINO RUSSO RUY SAAD SABATINI SACRAMENTO SAID SALAMA SALATIEL SALDANHA SALERNO SALES SALIM SALLES SALOMAO SALVADORI SAMPAIO SANDER
SANDOVAL SANTANNA SANTILLI SAO SARAIVA SARMENTO SARTORI SARTO SASSO SAVIO SBARDELOTTO SCARPA SCHAEFER SCHIAVON SCHMITT SCHNEIDER SCHULTZ
SCHWARTZ SEABRA SEBASTIANI SEGURA SEIXAS SELVA SENA SENNA SEQUEIRA SERAFIM SERPA SERRAO SIGNORINI SILVEIRA SILVINO SIMAS SIMEAO SIMONETTI
SIMONSEN SINIMBU SIQUEIRA SOARES SOBREIRA SODRE SOLANO SOLER SOUTO SOUZA SPERANDIO STEFANI STEFANINI STEIN STEINER STOCCO STRAUSS SUASSUNA
SUZUKI TABORDA TACLA TAGLIARI TAKEDA TALARICO TAMBORIM TAMBURINI TANCREDO TAVARES TEBET TEIXEIRA TEODORO TEOTONIO TERRA TERRAS TESSER
TIBURCIO TOCANTINS TOFFOLI TOLEDO TOLENTINO TOMAS TOMAZ TOMAZELA TONIN TORRALBO TORRES TORRESAN TOSCANO TRAJANO TRAVAGLIA TRENTIN
TREVISAN TRINDADE TRISTAO TROIAN TUPINAMBA TURCI TURRA UBALDO ULHOA URBINA URIAS VACCARI VALADAO VALDIVIA VALE VALENCA VALERIANO VALLE
VALLIM VARELA VARGAS VARGEM VASCO VASQUEZ VAZ VEGA VELASCO VELLOSO VENTURINI VERA VERDE VERGUEIRO VERISSIMO VERNIZ VIANNA VICENTE VIDEIRA
VIEGAS VIEIRA VIGANO VILAR VILARINHO VILAS VILELA VILLAS VIOLA VISCONDE VITALINO VITOR VITORIA VIVEIROS VOLPE VOLTOLINI WAGNER WANDERLEY
WEBER WERNECK WILLE WINTER WOLF XAVIER YAMADA YOSHIDA YOUNG ZACARIAS ZAMPIERI ZANARDI ZANATTA ZANELATO ZANOTTO ZAPATA ZARDO ZEFERINO
ZELENTE ZENI ZIEGLER ZONTA ZORZO ZUCCHI ZUCCOLOTTO ZUNIGA
"""


# ── carga das listas (a grande, nomes_comuns.txt, vem do IBGE: Censos 1930–2010, ~64 mil nomes) ──
import os
import threading

_ARQ_NOMES = os.path.join(os.path.dirname(os.path.abspath(__file__)), "nomes_comuns.txt")
_DADOS = {"fortes": None, "raros": None, "sobrenomes": None}
_TRAVA = threading.Lock()


def _carregar():
    """Monta os conjuntos (uma vez; rápido, mas roda em segundo plano na abertura do programa)."""
    with _TRAVA:
        if _DADOS["fortes"] is not None:
            return
        fortes = {chave_fonetica(w) for w in _PRIMEIROS_TXT.split()}
        raros = set()
        try:
            with open(_ARQ_NOMES, encoding="utf-8") as f:
                linhas = f.read().splitlines()
            n_fortes = 0
            if linhas and linhas[0].startswith("#FORTES="):
                n_fortes = int(linhas[0].split("=")[1])
                linhas = linhas[1:]
            for i, nome in enumerate(linhas):
                if len(nome) >= 2:
                    (fortes if i < n_fortes else raros).add(chave_fonetica(nome))
        except (OSError, ValueError):
            pass                                  # sem o arquivo grande, vale a lista curta embutida
        raros -= fortes
        sobren = {chave_fonetica(w) for w in (_SOBRENOMES_TXT + " " + _SOBRENOMES_EXTRA_TXT).split()}
        _DADOS["raros"], _DADOS["sobrenomes"] = raros, sobren
        _DADOS["fortes"] = fortes


def _d():
    if _DADOS["fortes"] is None:
        _carregar()
    return _DADOS["fortes"], _DADOS["raros"], _DADOS["sobrenomes"]


threading.Thread(target=_carregar, daemon=True).start()


def eh_primeiro_nome(palavra: str) -> bool:
    f, r, _s = _d()
    k = chave_fonetica(palavra)
    return k in f or k in r


def eh_sobrenome(palavra: str) -> bool:
    return chave_fonetica(palavra) in _d()[2]


def conhecida(palavra: str) -> bool:
    return eh_primeiro_nome(palavra) or eh_sobrenome(palavra)


def pontuar_nome(nome: str) -> float:
    """Quanto o texto parece um nome de pessoa brasileira (0 = nada). Primeiro nome comum vale mais que sobrenome;
    nome raro (poucos registros no censo) vale menos."""
    fortes, raros, sobren = _d()
    palavras = [p for p in nome.split() if normalizar(p) not in _CONECT]
    if len(palavras) < 2:
        return 0.0
    pont = 0.0
    for i, p in enumerate(palavras):
        k = chave_fonetica(p)
        if normalizar(p) in NAO_NOME or len(k) < 2:
            return 0.0
        if i == 0:
            pont += 2.0 if k in fortes else (1.2 if (k in raros or k in sobren) else 0.3)
        else:
            pont += 1.5 if k in sobren else (1.2 if k in fortes else (0.8 if k in raros else 0.4))
    return pont


_PAL = r"[A-ZÀ-Ý][A-Za-zÀ-ÿ'’]+"
_RX_RODADA = re.compile(r"(?:" + _PAL + r"|(?:de|da|do|das|dos|e|DE|DA|DO|DAS|DOS|E))(?:[ \t]+(?:" + _PAL + r"|(?:de|da|do|das|dos|e|DE|DA|DO|DAS|DOS|E)))*")


def candidatos_comuns(texto: str, minimo: float = 3.0):
    """Procura no texto (sem rótulo) sequências que parecem 'Nome Sobrenome' usando a lista de nomes comuns.
    → [(nome, pontuação)], melhores primeiro (depois a ordem em que aparecem)."""
    if not texto:
        return []
    achados = {}
    ordem = 0
    for linha in re.split(r"[\r\n]+", texto):
        for m in _RX_RODADA.finditer(linha):
            tokens = m.group(0).split()
            antes = normalizar(linha[max(0, m.start() - 22):m.start()])
            na_assinatura = bool(re.search(r"\b(?:DR|DRA|DOUTOR|DOUTORA|MEDICO|MEDICA|CRM|PROF|PROFA|ENF)\b\.?\s*$", antes))
            n = len(tokens)
            for i in range(n):
                if normalizar(tokens[i]) in _CONECT:
                    continue
                for j in range(min(n, i + 6), i + 1, -1):
                    sub = tokens[i:j]
                    while sub and normalizar(sub[-1]) in _CONECT:
                        sub = sub[:-1]
                    if len(sub) < 2:
                        continue
                    nome = " ".join(sub)
                    pont = pontuar_nome(nome)
                    if na_assinatura and i == 0:
                        pont -= 3.0
                    if pont >= minimo:
                        ordem += 1
                        chave = normalizar(nome)
                        if chave not in achados or achados[chave][1] < pont:
                            achados[chave] = (nome, pont, ordem)
    lista = sorted(achados.values(), key=lambda x: (-x[1], x[2]))
    # não devolve sub-nomes de um nome melhor já achado (ex.: "Maria Souza" dentro de "Maria Souza Lima")
    final = []
    for nome, pont, _o in lista:
        nn = normalizar(nome)
        if any(nn in normalizar(f) for f, _p in final):
            continue
        final.append((nome, pont))
    return final


def melhor_nome_do_texto(texto: str, rotulos=None, frases=None, usar_comuns: bool = True):
    """→ (nome, origem) onde origem é 'rotulo' | 'comum' | ''."""
    rot = candidatos_rotulados(texto, rotulos, frases)
    melhor_rot = max(rot, key=lambda n: (pontuar_nome(n), -rot.index(n)), default="")
    if usar_comuns:
        com = candidatos_comuns(texto)
        if melhor_rot and pontuar_nome(melhor_rot) < 1.5 and com and com[0][1] >= 3.5:
            return com[0][0], "comum"                  # o rótulo pegou lixo; o nome comum é bem melhor
        if not melhor_rot and com:
            return com[0][0], "comum"
    if melhor_rot:
        return melhor_rot, "rotulo"
    return "", ""


def nome_do_arquivo(nome_arquivo: str) -> str:
    """Se o nome do arquivo já é um nome de pessoa ('maria souza.pdf', 'JOSE_LIMA_atestado.jpg'), devolve-o em maiúsculas."""
    stem = re.sub(r"\.[A-Za-z0-9]{2,4}$", "", nome_arquivo or "")
    palavras = [p for p in re.split(r"[\s_\-\.\(\)\[\]]+", stem) if p and not p.isdigit()]
    uteis = [p for p in palavras if normalizar(p) not in NAO_NOME]
    nome = " ".join(uteis)
    return nome.upper() if pontuar_nome(nome) >= 3.0 else ""


# ══════════════════════════════════════════════════════════════════════════════
#  3) Regras dos tipos de documento (sufixos)
# ══════════════════════════════════════════════════════════════════════════════
_OPS_OU = {"OR", "OU", "|"}
_OPS_E = {"AND", "E", "&", "+"}
_OPS_NAO = {"NOT", "NAO", "!"}


class ErroRegra(ValueError):
    pass


def _tokenizar_regra(regra: str):
    toks = []
    i, n = 0, len(regra)
    while i < n:
        c = regra[i]
        if c.isspace():
            i += 1
        elif c in "()":
            toks.append(("p", c))
            i += 1
        elif c in "\"“”":
            j = i + 1
            while j < n and regra[j] not in "\"“”":
                j += 1
            if j >= n:
                raise ErroRegra("falta fechar as aspas")
            toks.append(("t", normalizar(regra[i + 1:j]).strip()))
            i = j + 1
        elif c in "|&+!":
            toks.append(("op", {"|": "OR", "&": "AND", "+": "AND", "!": "NOT"}[c]))
            i += 1
        else:
            j = i
            while j < n and not regra[j].isspace() and regra[j] not in "()|&+!\"“”":
                j += 1
            w = normalizar(regra[i:j])
            if w in _OPS_OU:
                toks.append(("op", "OR"))
            elif w in _OPS_E:
                toks.append(("op", "AND"))
            elif w in _OPS_NAO:
                toks.append(("op", "NOT"))
            else:
                toks.append(("w", w))
            i = j
    return toks


def compilar_regra(regra: str):
    """Regra em texto → árvore. Palavras seguidas formam uma frase; OR/OU, AND/E, NOT/NAO, parênteses e "aspas"."""
    toks = _tokenizar_regra(regra or "")
    if not toks:
        raise ErroRegra("regra vazia")
    pos = [0]

    def ver():
        return toks[pos[0]] if pos[0] < len(toks) else (None, None)

    def ou():
        no = e()
        while ver() == ("op", "OR"):
            pos[0] += 1
            no = ("or", no, e())
        return no

    def e():
        no = nao()
        while ver() == ("op", "AND"):
            pos[0] += 1
            no = ("and", no, nao())
        return no

    def nao():
        if ver() == ("op", "NOT"):
            pos[0] += 1
            return ("not", nao())
        return atomo()

    def atomo():
        t, v = ver()
        if t == "p" and v == "(":
            pos[0] += 1
            no = ou()
            if ver() != ("p", ")"):
                raise ErroRegra("falta fechar o parêntese")
            pos[0] += 1
            return no
        if t == "t":
            pos[0] += 1
            return ("termo", v)
        if t == "w":
            palavras = []
            while ver()[0] == "w":
                palavras.append(ver()[1])
                pos[0] += 1
            return ("termo", " ".join(palavras))
        raise ErroRegra("esperava uma palavra" if t is None else f"não esperava “{v}” aqui")

    arv = ou()
    if pos[0] != len(toks):
        raise ErroRegra(f"sobrou “{toks[pos[0]][1]}” no fim")
    return arv


def validar_regra(regra: str) -> str:
    """'' se estiver certa; senão a mensagem do problema."""
    if not (regra or "").strip():
        return ""
    try:
        compilar_regra(regra)
        return ""
    except ErroRegra as e:
        return str(e)


def _tem_termo(termo: str, texto_norm: str) -> bool:
    if not termo:
        return False
    def _palavra(p):
        e = re.escape(p)
        return e[:-1] + "[AO]S?(?![A-Z])" if len(p) >= 5 and p[-1] in "AO" else e          # MEDICO = MEDICA, ATESTADO = ATESTADA
    padrao = r"(?<![A-Z0-9])" + r"\s+".join(_palavra(p) for p in termo.split())
    return re.search(padrao, texto_norm) is not None


def _avaliar(no, texto_norm, usados):
    k = no[0]
    if k == "termo":
        ok = _tem_termo(no[1], texto_norm)
        if ok:
            usados.append(no[1])
        return ok
    if k == "not":
        return not _avaliar(no[1], texto_norm, [])
    if k == "and":
        a = _avaliar(no[1], texto_norm, usados)
        b = _avaliar(no[2], texto_norm, usados)
        return a and b
    a = _avaliar(no[1], texto_norm, usados)
    b = _avaliar(no[2], texto_norm, usados)
    return a or b


def avaliar_regra(regra: str, texto: str):
    """→ (bate?, termos_que_bateram). Regra inválida ou vazia nunca bate."""
    try:
        arv = compilar_regra(regra)
    except ErroRegra:
        return False, []
    tn = re.sub(r"\s+", " ", normalizar(texto))
    usados = []
    ok = _avaliar(arv, tn, usados)
    return ok, (usados if ok else [])


def tipo_por_regras(tipos, regras: dict, texto: str):
    """Qual tipo (sufixo) as regras escolhem para este texto? → (tipo, termos) ou ('', []).
    Se mais de um bater, vale o que casou com as palavras mais longas (mais específico); empate: o primeiro da lista."""
    melhor = ("", [], 0)
    for t in tipos:
        regra = (regras or {}).get(t, "")
        if not regra.strip():
            continue
        ok, termos = avaliar_regra(regra, texto)
        if ok:
            pont = sum(len(x) for x in termos)
            if pont > melhor[2]:
                melhor = (t, termos, pont)
    return melhor[0], melhor[1]


REGRAS_PADRAO = {
    "ATESTADO": "atestado or atesto or atestamos",
    "DECLARAÇÃO": "declaracao or declaro or declaramos",
    "DECLARAÇÃO ACOMPANHANTE": "acompanhante",
}
