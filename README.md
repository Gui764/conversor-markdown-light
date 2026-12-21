# Conversor Rápido (versão light em C#)

Versão leve e rápida do [Conversor Markdown](https://github.com/Gui764/conversor-markdown), reescrita em
C# / .NET 8. Converte documentos para Markdown (`.md`) num único `.exe`, sem instalar nada.

| | Conversor Markdown (Python) | Conversor Rápido (C#) |
|---|---|---|
| Tamanho do `.exe` | ~120 MB | ~51 MB |
| Abrir a janela | ~7 s | menos de 1 s (depois da primeira vez) |
| Formatos | todos os do MarkItDown | os principais (lista abaixo) |

## Formatos da versão light

- **Documentos:** Word (`.docx`), Excel (`.xlsx`), PowerPoint (`.pptx`), PDF com texto
- **Web e dados:** HTML (`.html`, `.htm`), CSV, JSON, XML, texto (`.txt`, `.log`)
- **Imagens com OCR do Windows:** `.png`, `.jpg`, `.jpeg`, `.bmp`, `.gif`, `.tif`, `.tiff`. Tudo roda no
  computador; nada é enviado para a internet.

Ainda não suportados: áudio, `.doc`/`.xls` antigos, `.msg` do Outlook, `.epub`, `.zip`, `.ipynb`
e PDF digitalizado (só imagem).

## Uso

Abra o `ConversorRapido.exe`, arraste arquivos ou pastas para a lista e clique em **Converter**.
O `.md` é salvo ao lado do original, ou numa pasta escolhida, e nunca sobrescreve um arquivo existente.

Sem janela:

```
ConversorRapido.exe --converter <pasta-de-saída> <arquivo1> <arquivo2> ...
```

Isso grava os `.md` e um `relatorio.txt` na pasta de saída. O código de saída é 0 se tudo deu certo.

## Compilar

Requer o .NET 8 SDK.

```
dotnet test
dotnet publish src/ConversorRapido -c Release -o dist
```

## Créditos

Feito por Guilherme com a ajuda do [Claude Code](https://claude.com/claude-code). Bibliotecas:
Open XML SDK (Microsoft), PdfPig e ReverseMarkdown. Licença MIT.
