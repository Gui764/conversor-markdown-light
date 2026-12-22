# Guia do Conversor Markdown Light

## O que o programa faz

O Conversor Markdown Light transforma documentos, planilhas, apresentações, PDFs, páginas web e imagens em arquivos de texto Markdown (`.md`). Roda direto no Windows, sem instalação: é um único arquivo, o `ConversorMarkdownLight.exe`, com o .NET dentro.

O programa nunca apaga nem sobrescreve nada. Se já existir um `.md` com o mesmo nome, o novo recebe a extensão original no nome, por exemplo `dados (csv).md`, e depois `dados (csv 2).md`.

Tudo é processado no computador, inclusive o OCR. O programa não usa a internet.

## Como converter arquivos

Abra o `ConversorMarkdownLight.exe` com dois cliques. A primeira abertura depois de baixar pode levar alguns segundos; as seguintes, menos de 1 segundo.

A conversão tem duas etapas: primeiro você monta a lista, depois clica em **Converter**. Nada é convertido só por entrar na lista.

**1. Monte a lista** de uma destas formas:

- **Arrastar para a janela:** arraste arquivos ou pastas do Explorer até a lista.
- **Adicionar arquivos…** (ou Ctrl+O): selecione um ou vários arquivos (Ctrl ou Shift para selecionar vários).
- **Adicionar pasta…:** coloca na lista todos os arquivos suportados da pasta e das subpastas. Arquivos de formato não suportado, ocultos e do sistema (`desktop.ini`, `Thumbs.db`) ficam de fora.
- **Arrastar para o ícone do .exe:** solte arquivos ou pastas em cima do ícone do programa, no Explorer ou na Área de Trabalho. Ele abre com os arquivos na lista.

Os arquivos entram com o status **Na fila**. Adicionar de novo um arquivo que já está na lista não o duplica.

**2. Ajuste a lista, se quiser:** selecione arquivos e clique em **Remover** (ou aperte Delete), ou use **Limpar lista** para recomeçar. Remover da lista não apaga o arquivo do computador.

**3. Clique em Converter.** Arquivos adicionados depois entram na fila e são convertidos no próximo clique.

Durante a conversão, o mesmo botão vira **Cancelar**: o arquivo atual termina e os restantes voltam para a fila. Se você fechar o programa no meio, ele pergunta antes; os arquivos já convertidos ficam salvos.

## A tela do programa

| Parte | O que mostra ou faz |
| --- | --- |
| Adicionar arquivos, Adicionar pasta | Colocam arquivos na lista |
| Remover, Limpar lista | Tiram os arquivos selecionados ou esvaziam a lista |
| Lista de arquivos | Um arquivo por linha, com o status e o nome do `.md` gerado ou o motivo do erro |
| Pré-visualização | Mostra o Markdown do arquivo clicado (até 200 KB; abra o arquivo para ver o resto) |
| Salvar tudo nesta pasta | Grava todos os `.md` na pasta escolhida em vez de ao lado do original |
| Barra de progresso e resumo | Mostram o andamento e, no fim, quantos converteram, quantos deram erro e o tempo |
| Converter / Cancelar | Converte a fila ou interrompe a conversão |
| Abrir pasta dos convertidos | Abre o Explorer na pasta do `.md` selecionado, com o arquivo já marcado |
| Copiar Markdown | Copia o Markdown inteiro para colar em outro lugar (Ctrl+V) |
| Abrir .md | Abre o `.md` no programa padrão do Windows. Dois cliques na lista fazem o mesmo |

Os status possíveis são:

- **• Na fila:** aguardando o clique em Converter.
- **⟳ Convertendo:** em andamento.
- **✓ Convertido:** o `.md` foi criado.
- **✕ Erro:** o arquivo não pôde ser convertido. Clique na linha para ver a mensagem na pré-visualização.

## Opções

**Onde salvar**

- **Ao lado do original** (padrão): cada `.md` fica na mesma pasta do arquivo de origem.
- **Salvar tudo nesta pasta:** marque a opção e use **Escolher…** para definir a pasta. Todos os `.md` vão para ela.

A escolha fica salva e vale na próxima vez que o programa abrir. As configurações ficam em `%APPDATA%\ConversorMarkdownLight\config.json`. Apagar esse arquivo volta tudo ao padrão.

**Tema**

O programa usa o mesmo modo do Windows, claro ou escuro, e acompanha a troca se o Windows mudar de modo com o programa aberto. Para mudar, use **Configurações → Personalização → Cores** no Windows.

## Formatos suportados

| Tipo | Extensões | Como fica o .md |
| --- | --- | --- |
| Word | .docx | Títulos, listas, negrito, itálico, links e tabelas |
| Excel | .xlsx, .xls | Uma tabela por aba, com o nome da aba como título; datas no formato 2026-12-22 |
| PowerPoint | .pptx | Um bloco por slide, com o título, os textos, as tabelas e as notas |
| PDF | .pdf | O texto de cada página na ordem de leitura. Páginas digitalizadas passam pelo OCR |
| Web | .html, .htm | Títulos, listas, links e tabelas; scripts e estilos são removidos |
| Dados | .csv | Uma tabela Markdown |
| Dados | .json, .xml | O conteúdo num bloco de código (o JSON é reformatado com recuo) |
| Texto | .txt, .log | O próprio texto |
| Notebook | .ipynb | Células de texto como estão e células de código em blocos; as saídas das células ficam de fora |
| Livro digital | .epub | Título, autor e idioma no topo, depois os capítulos na ordem de leitura |
| E-mail do Outlook | .msg | Assunto como título, uma tabela com De, Para, Cc e Data, o corpo da mensagem e a lista de anexos (que não são convertidos) |
| Compactado | .zip | Cada arquivo de dentro convertido, com o caminho como título; os não suportados são listados no fim |
| Imagens | .png, .jpg, .jpeg, .bmp, .gif, .tif, .tiff | O texto lido pelo OCR |

Ainda não suportados: áudio (use o [Conversor Markdown](https://github.com/Gui764/conversor-markdown)) e o `.doc` antigo do Word (abra no Word e salve como `.docx`).

### OCR de imagens e PDFs digitalizados

O OCR usa o motor do próprio Windows, nos idiomas instalados no sistema, sem internet. Num PDF, as páginas sem texto selecionável (provas escaneadas, fotos de documentos) são desenhadas a 300 dpi e passam pelo OCR. Num PDF todo digitalizado, o `.md` ganha uma seção `## Página N` por página.

Texto impresso sai bem; letra de mão e fórmulas, não.

## Linha de comando

Para converter em lote, sem abrir a janela:

```powershell
ConversorMarkdownLight.exe --converter <pasta-de-saída> <arquivo1> <arquivo2> ...
```

O programa grava os `.md` na pasta de saída (criando-a, se precisar) e um `relatorio.txt` com uma linha por arquivo: `OK` ou `ERRO`, o tempo e o nome do `.md` ou o motivo do erro. Um erro num arquivo não interrompe os outros.

| Código de saída | Significado |
| --- | --- |
| 0 | Todos os arquivos foram convertidos |
| 1 | Algum arquivo deu erro (veja o `relatorio.txt`) |
| 2 | Argumentos errados ou pasta de saída inválida |

## Limites

- Arquivos de até 300 MB; formatos de texto (HTML, CSV, JSON, XML, TXT), até 50 MB.
- Documentos no formato antigo do Word e do PowerPoint (`.doc`, `.ppt`) dão erro.
- Uma pasta adiciona no máximo 20.000 arquivos de uma vez.
- Num `.zip`, são convertidos no máximo 1.000 arquivos e 300 MB descompactados. Um `.zip` dentro de outro não é aberto, e entradas com caminho suspeito (`..\`) são só listadas.
- Planilhas `.xls` e documentos do Office protegidos por senha dão erro.

## Problemas comuns

**O Windows mostra "O Windows protegeu o computador".** É o SmartScreen, porque o `.exe` não tem assinatura digital paga. Clique em **Mais informações → Executar assim mesmo**.

**"o Windows não tem nenhum idioma com OCR instalado".** Instale um idioma com reconhecimento óptico em **Configurações → Hora e idioma → Idioma e região → Adicionar um idioma**, marcando o recurso de OCR.

**O `.md` de um PDF saiu sem tabelas.** O PDF guarda só a posição das letras, não a estrutura da tabela. O texto vem em linhas, na ordem de leitura.

**O texto de uma imagem saiu com erros.** O OCR funciona melhor com texto impresso, nítido e reto. Fotos tortas, com pouca luz ou letra de mão dão resultado pior.

**Aconteceu um erro inesperado.** Os detalhes ficam em `%APPDATA%\ConversorMarkdownLight\erros.log`. Se puder, [abra uma issue](https://github.com/Gui764/conversor-markdown-light/issues/new/choose) com o trecho do log, sem dados pessoais.
