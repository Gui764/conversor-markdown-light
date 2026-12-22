# Como contribuir

Obrigado pelo interesse em melhorar o Conversor Markdown Light! Este guia explica como relatar problemas, sugerir ideias e enviar código.

## Relatar um problema ou sugerir uma ideia

Abra uma [issue](../../issues/new/choose) usando um dos modelos:

- **Relatar um problema:** diga o que fez, o que esperava e o que aconteceu, com a versão do programa (aparece no topo da janela) e do Windows.
- **Sugerir uma ideia:** descreva o problema que a ideia resolve.

Não anexe arquivos com informações pessoais ou confidenciais. Se o problema acontece com um arquivo específico, tente reproduzi-lo com um arquivo de exemplo.

## Preparar o ambiente

Requisitos: Windows 10 ou 11 e o [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0).

```powershell
git clone <url-do-seu-fork>
cd conversor-markdown-light
dotnet run --project src/ConversorRapido
```

## Enviar uma mudança

1. Crie um branch a partir de `main`: `git switch -c minha-melhoria`.
2. Faça a mudança e escreva ou ajuste os testes em `tests/ConversorRapido.Tests/`.
3. Confira antes de enviar (o projeto trata avisos como erros):

   ```powershell
   dotnet build
   dotnet test
   dotnet format --verify-no-changes
   ```

4. Registre a mudança em `CHANGELOG.md`, na seção "Não lançado".
5. Abra um pull request explicando o que mudou e por quê.

## Padrões do código

- Código, comentários, nomes e mensagens em português do Brasil.
- `ConversorRapido.Core` não depende da interface: todo formato novo entra nele, na tabela de `Conversor.cs`, e ganha teste.
- O programa não usa a internet. Nenhum recurso pode enviar arquivos para fora do computador.
- O programa nunca sobrescreve nem apaga arquivos do usuário.
- O `.exe` é publicado com *trimming*: evite reflexão. Depois de mudar a interface ou adicionar uma biblioteca, confira o `.exe` gerado por `dotnet publish`, não só o `dotnet run`.

## Publicar uma versão (mantenedores)

1. Atualize `<Version>` em `src/ConversorRapido/ConversorRapido.csproj` e o `CHANGELOG.md`.
2. Faça o commit e crie a tag: `git tag v1.2.3 && git push origin v1.2.3`.
3. O workflow de release testa, gera o `.exe` e publica a release no GitHub.
