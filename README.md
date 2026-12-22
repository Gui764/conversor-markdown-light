<p align="center">
  <img src="assets/icone.png" width="96" alt="Ícone do Conversor Markdown Light">
</p>

<h1 align="center">Conversor Markdown Light</h1>

<p align="center">
  Converta Word, Excel, PowerPoint, PDF (inclusive digitalizado), e-mails do Outlook, livros EPUB, notebooks, arquivos .zip, HTML e imagens em Markdown, no Windows, num único <code>.exe</code> que abre em menos de 1 segundo.
</p>

<p align="center">
  <a href="https://github.com/Gui764/conversor-markdown-light/actions/workflows/ci.yml"><img alt="CI" src="https://github.com/Gui764/conversor-markdown-light/actions/workflows/ci.yml/badge.svg"></a>
  <a href="https://github.com/Gui764/conversor-markdown-light/releases/latest"><img alt="Última versão" src="https://img.shields.io/github/v/release/Gui764/conversor-markdown-light?label=vers%C3%A3o"></a>
  <img alt="Licença MIT" src="https://img.shields.io/badge/licen%C3%A7a-MIT-blue">
  <img alt="Windows 10 e 11" src="https://img.shields.io/badge/Windows-10%20%7C%2011-0078D6">
  <img alt=".NET 8" src="https://img.shields.io/badge/.NET-8-512BD4">
  <img alt="Feito com Claude Code" src="https://img.shields.io/badge/feito%20com-Claude%20Code-D97757">
</p>

> [!NOTE]
> Esta é a versão leve, reescrita em C#, do [**Conversor Markdown**](https://github.com/Gui764/conversor-markdown). Foi **desenvolvida com o [Claude Code](https://claude.com/claude-code)**, o assistente de programação da Anthropic. É um projeto independente: não é um produto oficial da Microsoft nem da Anthropic.

<p align="center">
  <img src="docs/imagens/tela-escuro.png" width="820" alt="Tela do Conversor Markdown Light no modo escuro, com seis arquivos convertidos e a pré-visualização do Markdown de um documento do Word">
</p>

## Recursos

- **Rápido e pequeno:** um `.exe` de ~51 MB, com o .NET dentro, que abre em menos de 1 segundo.
- **Arraste e solte** arquivos ou pastas inteiras na janela ou no ícone do programa.
- **Lista de espera:** monte a lista, remova o que não quiser e só então clique em **Converter**.
- **Pré-visualização** do Markdown gerado, com botões para copiar e abrir.
- **OCR offline**: lê o texto de imagens e de PDFs digitalizados (provas escaneadas, fotos de documentos) com o OCR do próprio Windows.
- **Pasta de saída** à escolha, ou o `.md` ao lado do original.
- **Modo claro ou escuro**, igual ao do Windows, e que muda junto com o sistema.
- **Nunca sobrescreve** arquivos: se o `.md` já existir, o novo recebe outro nome.
- **Linha de comando** para converter em lote sem abrir a janela.
- **Tudo no computador**: nenhum arquivo é enviado para a internet.

## Download

1. Abra a página de [**Releases**](../../releases/latest).
2. Baixe o `ConversorMarkdownLight.exe` e abra. Não precisa instalar nada.

Também há um `.zip` com o mesmo `.exe`, a licença, o guia e as licenças das bibliotecas, e o arquivo `SHA256SUMS.txt` para conferir os downloads.

> [!TIP]
> Na primeira vez, o Windows SmartScreen pode avisar que o programa é de um "editor desconhecido", porque o executável não tem assinatura digital paga. Clique em **Mais informações → Executar assim mesmo**. O código está todo aqui, e o `.exe` de cada release é gerado automaticamente pelo GitHub Actions a partir dele.

**Requisitos:** Windows 10 (versão 1809) ou mais novo, 64 bits.

### Light ou completa?

| | Conversor Markdown (Python) | Conversor Markdown Light (C#) |
|---|---|---|
| Tamanho do `.exe` | ~120 MB | ~51 MB |
| Abrir a janela | ~7 s | menos de 1 s |
| Converter 17 arquivos de exemplo | 6,4 s | 1,3 s |
| Formatos | todos os do MarkItDown, inclusive áudio | todos os da versão completa, menos áudio (tabela abaixo) |

Precisa transcrever áudio? Use o [**Conversor Markdown**](https://github.com/Gui764/conversor-markdown/releases/latest).

## Como usar

1. Arraste arquivos ou pastas para a lista, ou clique em **Adicionar arquivos** (Ctrl+O) ou **Adicionar pasta**. Eles entram como **Na fila**.
2. Se quiser, tire arquivos com **Remover** (ou a tecla Delete) ou recomece com **Limpar lista**.
3. Clique em **Converter**. Durante a conversão, o botão vira **Cancelar**.
4. Clique num arquivo para ver o Markdown na pré-visualização. Use **Copiar Markdown**, **Abrir .md** ou **Abrir pasta dos convertidos**.

O guia completo, com todas as opções e soluções para problemas comuns, está em [`docs/GUIA.md`](docs/GUIA.md).

### Sem janela (linha de comando)

```powershell
ConversorMarkdownLight.exe --converter <pasta-de-saída> <arquivo1> <arquivo2> ...
```

Grava os `.md` e um `relatorio.txt` na pasta de saída, sem sobrescrever nada. O código de saída é `0` se tudo converteu, `1` se algum arquivo deu erro e `2` se os argumentos estão errados.

## Formatos suportados

| Tipo | Extensões |
|---|---|
| Documentos | `.docx`, `.pptx`, `.pdf`, `.epub` |
| Planilhas e dados | `.xlsx`, `.xls`, `.csv`, `.json`, `.xml` |
| Web e texto | `.html`, `.htm`, `.txt`, `.log`, `.ipynb` |
| E-mail e pacotes | `.msg` (Outlook), `.zip` (converte cada arquivo de dentro) |
| Imagens (OCR) | `.png`, `.jpg`, `.jpeg`, `.bmp`, `.gif`, `.tif`, `.tiff` |
| PDF digitalizado (OCR) | páginas sem texto selecionável são desenhadas a 300 dpi e passam pelo OCR; cada página ganha um título `## Página N` |

O `.doc` antigo do Word (97–2003) não é convertido; abra-o no Word e salve como `.docx`.

O OCR lê bem texto impresso; letra de mão e fórmulas, não. Ele usa os idiomas instalados no Windows.

## Privacidade

Todo o processamento acontece no seu computador, inclusive o OCR, feito pelo próprio Windows. O programa não usa a internet.

As configurações ficam em `%APPDATA%\ConversorMarkdownLight\config.json`, e erros inesperados são registrados em `%APPDATA%\ConversorMarkdownLight\erros.log`.

## Compilar a partir do código

Requisitos: Windows 10 ou 11 e o [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0).

```powershell
git clone https://github.com/Gui764/conversor-markdown-light.git
cd conversor-markdown-light
dotnet run --project src/ConversorRapido    # abre o programa
```

### Testes e qualidade

```powershell
dotnet test                           # testes automáticos (xUnit)
dotnet format --verify-no-changes     # formatação do código
```

### Gerar o executável

```powershell
dotnet publish src/ConversorRapido -c Release -o dist
```

O resultado fica em `dist\ConversorMarkdownLight.exe`. Ao publicar uma tag `vX.Y.Z` no GitHub, o workflow [`release.yml`](.github/workflows/release.yml) testa, gera o executável e cria a release automaticamente.

## Estrutura do projeto

```
├── src/
│   ├── ConversorRapido/          # programa: janela (Windows Forms) e linha de comando
│   │   ├── Program.cs            # ponto de entrada e modo --converter
│   │   ├── JanelaPrincipal.cs    # interface
│   │   └── Configuracao.cs       # preferências salvas
│   └── ConversorRapido.Core/     # conversão, sem dependência da interface
│       ├── Conversor.cs          # tabela de formatos, limites e gravação segura
│       ├── Conversores.cs        # Word, Excel, PowerPoint, PDF, HTML, CSV, JSON, XML e texto
│       ├── Conversores2.cs       # notebook, EPUB, .zip, e-mail do Outlook e Excel antigo
│       └── Ocr.cs                # OCR do Windows para imagens e PDFs digitalizados
├── tests/ConversorRapido.Tests/  # testes automáticos (xUnit)
├── assets/                       # ícone
├── docs/                         # guia de uso e imagens
├── .github/                      # CI, releases, modelos de issue e PR
└── ConversorRapido.sln
```

## Contribuindo

Sugestões e correções são bem-vindas. Leia o [guia de contribuição](CONTRIBUTING.md) e o [código de conduta](CODE_OF_CONDUCT.md). Para falhas de segurança, siga a [política de segurança](SECURITY.md).

## Créditos

- Desenvolvido por **Guilherme**, com o **[Claude Code](https://claude.com/claude-code)** (Anthropic).
- Bibliotecas: [Open XML SDK](https://github.com/dotnet/Open-XML-SDK) (Microsoft), [PdfPig](https://github.com/UglyToad/PdfPig), [ReverseMarkdown](https://github.com/mysticmind/reversemarkdown-net), [AngleSharp](https://github.com/AngleSharp/AngleSharp), [ExcelDataReader](https://github.com/ExcelDataReader/ExcelDataReader) e [OpenMcdf](https://github.com/ironfede/openmcdf). OCR pelo motor do próprio Windows (`Windows.Media.Ocr`).
- Lista completa de componentes e licenças: [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).

## Licença

Distribuído sob a [licença MIT](LICENSE). © 2026 Guilherme.
