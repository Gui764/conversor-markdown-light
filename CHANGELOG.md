# Histórico de mudanças

Todas as mudanças relevantes deste projeto ficam registradas aqui.

O formato segue o [Keep a Changelog](https://keepachangelog.com/pt-BR/1.1.0/), e o projeto usa [Versionamento Semântico](https://semver.org/lang/pt-BR/).

## [Não lançado]

## [0.2.0] - 2026-12-22

### Adicionado

- **Cinco formatos novos**, que antes só a versão em Python convertia:
  - **`.zip`**: cada arquivo suportado de dentro é convertido, com o caminho como título; os não suportados são listados no fim. Limites de 1.000 arquivos e 300 MB descompactados; um `.zip` dentro de outro não é aberto.
  - **`.epub`**: título, autor e idioma no topo, depois os capítulos na ordem de leitura.
  - **`.msg`** (Outlook): assunto, De, Para, Cc, Data, o corpo da mensagem (em texto ou HTML) e a lista de anexos.
  - **`.ipynb`** (Jupyter): células de texto e de código.
  - **`.xls`** (Excel 97–2003): uma tabela por aba, como no `.xlsx`. Um `.xlsx` renomeado para `.xls` também converte.
- Bibliotecas novas: ExcelDataReader (MIT) e OpenMcdf (MPL 2.0). O `.exe` cresceu menos de 0,1 MB.
- README com captura de tela, comparação com a versão em Python e instruções completas.
- Guia de uso em `docs/GUIA.md`.
- CI no GitHub Actions: compila, roda os testes e confere a formatação a cada push e pull request.
- Release automática: uma tag `vX.Y.Z` gera o `.exe`, o `.zip` e o `SHA256SUMS.txt`.
- Guia de contribuição, código de conduta, política de segurança e modelos de issue e pull request.
- Dependabot para manter as bibliotecas e as actions atualizadas.

### Corrigido

- Os números nas mensagens de erro saem sempre no formato brasileiro (100.000), mesmo num Windows em outro idioma.
- Um `.xlsx` que na verdade é um `.xls` explica que basta renomear o arquivo.

### Segurança

- `.zip` e `.epub` são checados contra "zip bombs" (tamanho declarado, razão de compressão e bytes reais lidos), e os nomes de dentro do `.zip` nunca viram caminho no disco.
- O XML do `.epub` é lido sem DTD nem entidades externas.

## [0.1.0] - 2026-12-22

Primeira versão pública.

### Adicionado

- Conversão para Markdown de Word (`.docx`), Excel (`.xlsx`), PowerPoint (`.pptx`), PDF, HTML, CSV, JSON, XML e texto.
- OCR de imagens com o motor do próprio Windows, sem internet.
- OCR de PDF digitalizado: as páginas sem texto selecionável são desenhadas a 300 dpi e passam pelo OCR; cada página ganha um título `## Página N`.
- Janela com lista de espera, arrastar e soltar arquivos e pastas (também no ícone do `.exe`), pré-visualização, Copiar Markdown, Abrir .md e Abrir pasta dos convertidos.
- Botão Cancelar durante a conversão e aviso ao fechar no meio de uma conversão.
- Opção de salvar tudo numa pasta escolhida; configurações salvas entre usos.
- Modo claro ou escuro, acompanhando o Windows.
- Modo de linha de comando `--converter`, com `relatorio.txt` e código de saída.
- Gravação atômica que nunca sobrescreve arquivos existentes.
- Um único `.exe` de ~51 MB, com o .NET dentro.

[Não lançado]: ../../compare/v0.2.0...HEAD
[0.2.0]: ../../compare/v0.1.0...v0.2.0
[0.1.0]: ../../releases/tag/v0.1.0
