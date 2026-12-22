# Política de segurança

## Versões com suporte

Apenas a versão mais recente publicada em [Releases](../../releases) recebe correções de segurança.

## Como relatar uma vulnerabilidade

**Não abra uma issue pública** para falhas de segurança.

Use o recurso [**Report a vulnerability**](../../security/advisories/new) do GitHub (aba *Security* do repositório). Inclua:

- a versão do programa e do Windows;
- os passos para reproduzir o problema;
- o impacto que você identificou.

Você deve receber uma resposta em até 7 dias. Depois da correção, a falha é divulgada com crédito a quem a relatou, se a pessoa quiser.

## O que o programa faz com seus arquivos

- Lê apenas os arquivos e pastas que você escolhe ou arrasta.
- Cria arquivos `.md` novos e nunca sobrescreve ou apaga arquivos existentes.
- Todo o processamento, inclusive o OCR, roda no seu computador. O programa não usa a internet.
- Arquivos maliciosos (documentos protegidos ou malformados, "zip bombs", XML aninhado demais) são recusados com uma mensagem de erro, sem derrubar o programa.
