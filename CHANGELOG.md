# Histórico de mudanças

Todas as mudanças relevantes deste projeto ficam registradas aqui.

O formato segue o [Keep a Changelog](https://keepachangelog.com/pt-BR/1.1.0/), e o projeto usa [Versionamento Semântico](https://semver.org/lang/pt-BR/).

## [Não lançado]

### Adicionado

- README com captura de tela, comparação com a versão em Python e instruções completas.
- Guia de uso em `docs/GUIA.md`.
- CI no GitHub Actions: compila, roda os testes e confere a formatação a cada push e pull request.
- Release automática: uma tag `vX.Y.Z` gera o `.exe`, o `.zip` e o `SHA256SUMS.txt`.
- Guia de contribuição, código de conduta, política de segurança e modelos de issue e pull request.
- Dependabot para manter as bibliotecas e as actions atualizadas.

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

[Não lançado]: ../../compare/v0.1.0...HEAD
[0.1.0]: ../../releases/tag/v0.1.0
