# Central PDF

Programas para Windows para o dia a dia de um escritório com PDFs, documentos e e-mails. Três programas:

| Programa | Para quê | Arquivo |
|---|---|---|
| **Central PDF** | Menu com 17 ferramentas para PDF e arquivos: editar páginas, juntar, preparar para protocolo, bloquear com senha e marca d'água, tarjar dados sensíveis, preencher formulários, comparar (PDF, Word e Excel), converter, buscar, renomear, classificar e enviar para as pastas, com IA local opcional. Digite o que quer fazer e ele indica a ferramenta. | `Instalar_Central_PDF.exe` (instalador) ou `Central_PDF.zip` |
| **Organizador Outlook** | Organiza a Caixa de Entrada do Outlook por regras (pasta e termos como `de:`, `assunto:`, com `and`/`or`/`not`): simula antes, move e desfaz. Precisa do Outlook clássico. | `Organizador_Outlook.zip` |
| **Renomear Docs** | Confere documentos (atestados, declarações…) um a um: o OCR sugere o nome da pessoa e o tipo, você confirma e ele renomeia e envia para as pastas. | `Renomear_Docs.zip` |

**[⬇ Baixar o instalador do Central PDF](../../releases/latest/download/Instalar_Central_PDF.exe)** (Windows de 64 bits, cerca de 120 MB) · [ver todos os arquivos](../../releases/latest)

## Seus documentos e a internet

Os documentos são tratados no próprio computador: o conteúdo deles não é enviado para a internet. A internet é usada para:

- o Central PDF e o Renomear Docs, ao abrir, consultarem este repositório e avisarem se há versão nova (a atualização só é baixada se você mandar);
- baixar a atualização ou outro programa da família, quando você pedir;
- baixar, uma única vez e só se você pedir, a IA local ou o modelo da busca por significado (do GitHub e do Hugging Face);
- instalar as bibliotecas, na versão em ZIP.

## Baixar e instalar

### Central PDF pelo instalador (mais fácil)

Já leva junto o Python, o OCR (Tesseract, com português e inglês) e o Poppler. Não precisa instalar mais nada.

1. Baixe `Instalar_Central_PDF.exe` em **[Releases](../../releases/latest)** e execute.
2. O instalador não é assinado digitalmente. Se o Windows mostrar "O Windows protegeu o computador", clique em **Mais informações** e depois em **Executar assim mesmo**.
3. Siga as telas. A instalação é só para o seu usuário e não pede senha de administrador. Escolha os atalhos que quiser deixar marcados: Área de Trabalho, "Abrir no Central PDF" no botão direito dos PDFs e "Enviar para".

Para desinstalar: Configurações do Windows › Aplicativos. O desinstalador pergunta se apaga também as suas configurações e a memória do programa.

> O instalador é novo e foi testado, até agora, em um único computador. Quem já usa a versão em ZIP não precisa trocar.

### Pelo ZIP (os três programas)

Renomear Docs e Organizador Outlook, por enquanto, só vêm em ZIP.

1. Instale o **Python 3.10 ou superior** (<https://www.python.org/downloads/>) e marque **Add python.exe to PATH** na primeira tela do instalador.
2. Em **[Releases](../../releases/latest)** baixe `Central_PDF.zip`, `Renomear_Docs.zip` e/ou `Organizador_Outlook.zip` e **descompacte** em qualquer pasta (não rode de dentro do ZIP).
3. Dê dois cliques em `Instalar_Dependencias.bat` (precisa de internet). Ele instala as bibliotecas e, no Central e no Renomear Docs, pergunta se você quer instalar o Tesseract (OCR) que acompanha o pacote.
4. Para abrir: `Abrir Central PDF.bat` (ou `Abrir Renomear Docs.bat`, `Abrir Organizador Outlook.bat`). O instalador de dependências oferece criar um atalho na Área de Trabalho. Para ter "Abrir no Central PDF" no botão direito dos PDFs, rode `Instalar menu botao direito.bat`.

O Poppler já vem no pacote do Central. O Tesseract só é necessário para OCR (PDF escaneado: renomear pelo conteúdo, tarjar dados, deixar o PDF pesquisável).

Dentro do Central ou do Renomear Docs, na janela de versão, **Outros programas…** instala os demais ao lado (eles precisam do Python).

## O que o Central PDF faz

Em **Buscar ação** (Ctrl+K) você digita "dividir", "numerar folhas", "comprimir"… e executa com Enter. Também dá para arrastar arquivos para a janela.

**Editar e preparar**
- **Editar PDF (visual)** – veja as páginas e arraste: remova, gire (90° e 180°), reordene, duplique, insira ou substitua páginas de outro PDF, acrescente páginas em branco (inclusive "branca nos ímpares", para imprimir frente e verso) e escreva nas páginas (texto, carimbo, assinatura).
  - **Divida** ao meio, em partes iguais, a cada N páginas, pelos marcadores, antes das páginas que contêm um texto ou por limite de MB, e **dê nome a cada parte**.
  - Numere e carimbe com prévia, comprima, higienize ao salvar, **salve na mesma pasta do PDF** ou envie o resultado direto para outra ferramenta. Desfazer com histórico.
  - Painel **Ocultar dados** (valores em R$, nomes, CPF, NIT, RG, CNPJ, nascimento, telefone, e-mail e textos extras): funciona em páginas giradas e escaneadas e remove o texto de verdade ao salvar.
  - O arquivo original só é alterado se você escolher **Por cima do original** (o programa pede confirmação).
- **Juntar PDFs** – em sequência (ordem natural: 1, 2, 3 … 10, 11) ou intercalando frente e verso. Opcional: **índice clicável**, **marcadores** e numeração de folhas (fls. 1/21), para processos e petições.
- **Preparar para protocolo** – numerar folhas, **numeração Bates** (PROC-000123), reduzir/dividir por tamanho (limite do tribunal), OCR pesquisável, endireitar/girar, páginas por folha, **carimbo, marca d'água e papel timbrado**, **higienizar** o PDF (tira metadados, comentários, anexos e JavaScript antes de enviar) e **blindar** o PDF (vira só imagens, cifrado e sem permissão de alteração; veja “Bloquear e blindar”, abaixo).
- **Tarjar dados sensíveis** – cobre ou apaga os dados acima em vários arquivos.
- **Bloquear arquivos** – coloca **senha para abrir**, **bloqueia a edição** e/ou carimba uma **marca d'água com o seu logo** em PDF, Word (`.docx`, `.doc`) e Excel (`.xlsx`, `.xls`), e tira o bloqueio para quem sabe a senha. Sempre grava uma cópia; aceita arrastar arquivos e pastas; tem Desfazer.
- **Formulários** – preenche campos na tela, ou gera um PDF por linha de uma planilha, e **achata** (campos e comentários viram conteúdo fixo).
- **Comparar arquivos** – mostra o que mudou entre duas versões em **PDF, Word ou Excel**, até de tipos diferentes (a minuta em Word contra o PDF assinado). Lista o que saiu e o que entrou, marca o texto nos PDFs (vermelho o que saiu, verde o que entrou) e gera um relatório em PDF. Em Word compara parágrafos e tabelas; em Excel, célula a célula, com as fórmulas (uma linha inserida não vira “tudo mudou”), e entrega também uma lista das diferenças em Excel. PDF escaneado precisa de OCR antes; Word e Excel antigos (`.doc`, `.xls`) precisam do Microsoft Office instalado.
- **Automatizar em lote** – monte uma receita (sequência de passos), salve e aplique em todos os PDFs de uma pasta; tem modo *simular*.

**Digitalização (scanner)**
- **Separar por QR** – imprime *folhas separadoras* com QR code; você digitaliza a pilha toda num PDF só e o programa corta em cada folha (nome automático “Nome - TIPO.pdf” se a folha tiver nome e tipo).
- **Limpar scans** – tira páginas em branco e a borda escura do scanner (sem apagar nada do arquivo).
- **Pasta vigiada** – olha a pasta do scanner e trata sozinho cada PDF novo (receita, separar por QR ou limpar); o original vai para “Processados”.

**Converter**
- **Converter arquivos** – para PDF (imagens, Word, Excel) e de PDF (imagens, texto, Word, Excel). Word e Excel usam o Microsoft Office ou o LibreOffice; sem eles, `.docx` e planilhas saem em um modo simples, sem a formatação completa.

**Nomes e pastas**
- **Buscar texto ou nome** – acha e extrai as páginas que contêm um nome ou texto (texto do PDF ou OCR). No **índice de pastas**, pesquisa em segundos em todos os PDFs de uma vez: várias palavras, "frase exata", -excluir, OU, e também **por significado** (veja abaixo).
- **Renomear arquivos** – pelo conteúdo (OCR + planilha), **pelo título do PDF digital**, corrigir nomes, sufixos.
- **Classificar documentos** – **aprende com os seus exemplos** e sugere o tipo de cada documento novo (atestado, laudo, contrato…) e quem emitiu, com um grau de confiança. Depois renomeia ou separa em pastas, com desfazer.
- **Listar nomes e códigos** – a partir dos nomes dos arquivos ou do conteúdo.
- **Criar pastas** – cria a pasta de uma pessoa já com as subpastas de uma regra que você edita.
- **Enviar para as pastas** – você monta um **mapa de pastas** (pasta principal › subpastas › pasta de cada pessoa, com o padrão do nome: `{nome}`, `{codigo} - {nome}`…) ou importa de uma pasta que já existe. O programa descobre de quem é cada arquivo pelo nome e o envia para o lugar certo. É possível conferir antes, nunca sobrescreve e desfaz.

## Busca por significado e IA local (opcionais)

Os dois recursos rodam no seu computador, só no processador (não precisa de placa de vídeo), e **só são baixados se você pedir**. O programa funciona normalmente sem eles.

A aba **IA no programa**, no fim do menu lateral, reúne tudo: mostra o que está instalado, permite instalar ou remover cada modelo e tem um botão para ir direto a cada lugar em que a IA é usada. Também mostra o que já funciona sem baixar nada: a classificação que aprende com os seus exemplos e a busca de ações (Ctrl+K).

**Busca por significado** – em vez da palavra exata, você descreve o assunto (ex.: "devolver o apartamento alugado antes do prazo") e o programa mostra primeiro as páginas mais parecidas, mesmo escritas de outro jeito.

1. Em **Buscar texto ou nome › Índice de pastas**, marque **Preparar também a busca por significado** e escolha o modelo em **Modelo…** (cerca de 150 MB no modelo rápido; o mais preciso tem cerca de 610 MB e é muito mais lento).
2. Adicione as pastas e atualize o índice. Só a primeira vez demora; depois entra apenas o que mudou.
3. Em **Pesquisar**, escolha **por significado**.

Nomes próprios, números e "frases entre aspas" ganham destaque. É uma ajuda para achar: os resultados vêm por ordem de semelhança e não garantem que nada ficou de fora. PDF escaneado só entra com o OCR ligado.

**IA local** (cerca de 1,1 GB) – instale na aba **IA no programa**, em **Instalar / gerenciar…**. Ajuda em três pontos:

- **Criar pastas › Regra com IA** – monta as subpastas a partir de uma descrição em português;
- **Enviar para as pastas › Mapa de pastas › Montar com IA** – monta o mapa a partir de uma descrição ou de uma lista de pastas;
- **Classificar documentos › Perguntar à IA** – dá uma segunda opinião sobre o tipo.

Não é um bate-papo sobre os documentos. É um modelo pequeno e **pode errar**, principalmente no tipo de documento: ela só sugere, e você confere antes de usar. O programa que roda o modelo (`llama-server.exe`) não é assinado; se o antivírus reclamar, libere a pasta `%APPDATA%\CentralPDF\ia`.

## Bloquear e blindar: o que protegem e o que não

Duas ferramentas ajudam a mandar um documento que a outra pessoa só pode ver:

- **Bloquear arquivos** (PDF, Word e Excel). A *senha para abrir* criptografa o arquivo. *Bloquear a edição* deixa abrir, mas não alterar; no PDF você escolhe o que continua liberado (imprimir, copiar, editar, anotar). As senhas não ficam guardadas em configuração, log nem arquivo temporário. PDF e a proteção das planilhas `.xlsx` funcionam sem nenhum programa extra. Os arquivos Word, a senha para abrir do Excel e os formatos antigos (`.doc`, `.xls`) usam o **Microsoft Word/Excel instalado** no computador (sem ele, esses arquivos são pulados). De um arquivo antigo, a cópia sai em `.docx` ou `.xlsx`. O Word só considera os 15 primeiros caracteres da senha de edição.
  - No Word há duas formas de bloquear a edição: **travar o documento** (recomendado; as cópias salvas continuam travadas) ou **só perguntar a senha ao abrir** (quem abre como somente leitura consegue salvar uma cópia e editar).
  - A **marca d'água** usa a imagem que você escolher, em seis modelos (grade diagonal, uma faixa diagonal, grande no centro, grande na diagonal, pequena no rodapé e pequena no canto), com ajuste de intensidade e miniatura antes de bloquear. Pode ser usada com ou sem senha. No Excel ela vai no cabeçalho: aparece na visualização de página e na impressão.
- **Blindar** (Preparar para protocolo › Blindar). Transforma o PDF em um PDF **só de imagens**: não há texto para selecionar nem para editar, nem formulário, comentário, anexo, marcador ou metadado. O arquivo é cifrado (AES-256) com as permissões de alteração desligadas. Dá para gravar uma marca d'água nos pixels e escolher a resolução. O programa reabre o resultado, confere tudo e mostra o SHA-256, que serve para provar depois que o arquivo enviado não foi alterado.

**Os limites, sem rodeio.** Bloquear a edição é uma barreira, não um cofre: o bloqueio depende de o programa que abre o arquivo obedecê-lo, e há ferramentas que o ignoram. Só a senha para abrir criptografa de verdade (e quem a tem vê tudo). Blindar dificulta muito, porque não sobra texto para editar, mas não impede: quem tiver tempo pode refazer o texto por OCR. Guarde sempre o original, e divida ou reduza o PDF **antes** de blindar.

## Renomear Docs

Para quem recebe muitos documentos (atestados, declarações, certidões…) e precisa nomear cada um com **NOME - TIPO**:
- A pasta é opcional: você pode **arrastar** PDFs, fotos ou pastas para a janela.
- O OCR lê o documento e sugere o nome da pessoa: acha depois de rótulos como "Paciente:", "Nome:", "Pessoa:", "Name:" e frases como "Atesto que…". Funciona mesmo **sem planilha**, graças a uma lista de cerca de 64 mil nomes (Censos do IBGE) e sobrenomes comuns. Com uma planilha de nomes, ele corrige e confirma.
- O **tipo** (sufixo) pode ser escolhido por **regras**, por exemplo `atestado or medico`.
- Se a planilha tiver número de registro (RE, matrícula…), o campo aparece e pode entrar no nome do arquivo.
- Renomeia e envia só no fim, com numeral romano para repetidos (II, III), cópia opcional para uma pasta de rede e **desfazer**.

## Cadastro configurável

Para identificar pessoas (clientes, funcionários, processos…) o programa lê uma planilha sua (Excel ou CSV). Em **Formato do cadastro** você aponta qual coluna é o código (RE, CPF, nº do processo…), qual é o nome e, se quiser, a situação; também a linha do cabeçalho, a aba e o separador. Serve para qualquer planilha.

## Visual

Doze visuais (Neutro claro, Grafite, Escuro, Alto contraste, Azul clássico, Rosa suave, Lilás, Roxo, Noite roxa, Menta pastel, Pêssego e Céu pastel), em **Visual do programa**. Funciona com o zoom do Windows e tem zoom próprio de 75% a 150% (botões A－ A＋ ou Ctrl + / Ctrl − / Ctrl 0). O menu lateral tem ícones de linha e pode ser recolhido (Ctrl+B) para liberar espaço. Os ícones são do Fluent UI System Icons, da Microsoft (licença MIT).

## Atualização

No Central PDF: **⋯ Mais › Versão … · buscar atualização**. Nos outros programas, pelo botão de versão. O programa consulta a última *Release* deste repositório e baixa só o que mudou. Suas configurações, logs e ferramentas (Tesseract/Poppler) não são tocados; os arquivos antigos ficam em `_backup_atualizacao`.

Vale também para quem usou o instalador. Se uma versão futura precisar de um componente novo, será preciso baixar o instalador de novo.

> O antigo **Editor PDF** foi unificado ao Central: a mesma mesa de páginas está em **Editar PDF (visual)**. Quem usava o Editor deve passar a usar o Central PDF.

## Onde ficam os seus dados

Tudo no seu computador:

- `%APPDATA%\CentralPDF\caminhos.json` – caminhos e escolhas gerais.
- `%APPDATA%\CentralPDF\indice_pdf.sqlite` – o índice de pastas. **Ele contém o texto dos PDFs indexados.**
- `%APPDATA%\CentralPDF\aprendizado.sqlite` – a memória do Classificar documentos (palavras, nomes e caminhos dos arquivos usados como exemplo).
- `%APPDATA%\CentralPDF\ia` – a IA local e os modelos, se você instalar (a pasta pode ser outra, se você escolher).
- Opções de cada ferramenta e logs: na pasta do programa (`.json` e `logs\`). Na versão instalada, é `%LOCALAPPDATA%\Programs\Central PDF\app`. A atualização não os apaga.

Em computador compartilhado ou com documentos sigilosos, proteja essas pastas como protege os próprios documentos.

## Requisitos

Windows. O instalador do Central PDF precisa de Windows de 64 bits e já traz o resto (exceto o Microsoft Word/Excel, só necessário para bloquear arquivos Word, colocar senha para abrir em Excel e ler os formatos antigos `.doc` e `.xls`). Na versão em ZIP é preciso Python 3.10 ou superior; as bibliotecas (listadas em `requirements.txt` dentro de cada pacote) são instaladas pelo `Instalar_Dependencias.bat`. O código do programa são arquivos `.py`, dentro dos ZIPs e na pasta `app` do instalador.

## Observações

- Dúvidas ou problemas: abra uma *issue* aqui no GitHub (não anexe documentos de clientes).
- Confira sempre o resultado antes de usar um documento, principalmente tarjas, OCR, divisões e sugestões automáticas.
