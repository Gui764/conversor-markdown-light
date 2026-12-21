using System.Text;
using System.Text.RegularExpressions;

namespace ConversorRapido.Core;

/// <summary>Resultado da conversão de um arquivo: o .md gravado ou a mensagem de erro.</summary>
public sealed record Resultado(string Origem, string? Destino, string? Erro)
{
    public bool Ok => Erro is null;
}

/// <summary>Erro esperado de conversão, com mensagem pronta para mostrar ao usuário.</summary>
public sealed class ConversaoException : Exception
{
    public ConversaoException(string mensagem) : base(mensagem) { }
    public ConversaoException(string mensagem, Exception interna) : base(mensagem, interna) { }
}

/// <summary>Ponto de entrada da conversão para Markdown.</summary>
public static class Conversor
{
    public const long Megabyte = 1024L * 1024;
    public const long LimiteArquivo = 300 * Megabyte;

    private delegate Task<string> Funcao(string caminho, CancellationToken ct);

    private static Funcao Sincrono(Func<string, string> f) => (c, _) => Task.FromResult(f(c));

    private static readonly Dictionary<string, Funcao> Tabela = new(StringComparer.OrdinalIgnoreCase)
    {
        [".docx"] = Sincrono(Word.Converter),
        [".xlsx"] = Sincrono(Excel.Converter),
        [".pptx"] = Sincrono(PowerPoint.Converter),
        [".pdf"] = Sincrono(Pdf.Converter),
        [".html"] = Sincrono(Html.Converter),
        [".htm"] = Sincrono(Html.Converter),
        [".csv"] = Sincrono(Csv.Converter),
        [".json"] = Sincrono(Texto.ConverterJson),
        [".xml"] = Sincrono(c => Texto.ConverterCodigo(c, "xml")),
        [".txt"] = Sincrono(Texto.Converter),
        [".log"] = Sincrono(Texto.Converter),
        [".png"] = Ocr.ConverterAsync,
        [".jpg"] = Ocr.ConverterAsync,
        [".jpeg"] = Ocr.ConverterAsync,
        [".bmp"] = Ocr.ConverterAsync,
        [".gif"] = Ocr.ConverterAsync,
        [".tif"] = Ocr.ConverterAsync,
        [".tiff"] = Ocr.ConverterAsync,
    };

    /// <summary>Extensões aceitas pela versão light (com o ponto, em minúsculas).</summary>
    public static IReadOnlyCollection<string> Extensoes => Tabela.Keys;

    public static bool Suportado(string caminho) => Tabela.ContainsKey(Path.GetExtension(caminho));

    /// <summary>Converte o arquivo e devolve o Markdown, sem gravar nada.</summary>
    /// <exception cref="ConversaoException">Arquivo ausente, grande demais, não suportado ou ilegível.</exception>
    public static async Task<string> ParaMarkdownAsync(string caminho, CancellationToken ct = default)
    {
        var info = new FileInfo(caminho);
        if (!info.Exists)
            throw new ConversaoException("o arquivo não existe mais.");
        if (info.Length > LimiteArquivo)
            throw new ConversaoException($"o arquivo passa do limite de {LimiteArquivo / Megabyte} MB.");
        if (!Tabela.TryGetValue(info.Extension, out var funcao))
            throw new ConversaoException($"o formato {info.Extension} ainda não é suportado na versão light.");

        try
        {
            return Normalizar(await funcao(info.FullName, ct).ConfigureAwait(false));
        }
        catch (Exception e) when (e is ConversaoException or OperationCanceledException)
        {
            throw;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            throw new ConversaoException("não foi possível ler o arquivo: " + e.Message, e);
        }
        catch (Exception e)
        {
            // As bibliotecas de leitura lançam tipos variados para arquivos corrompidos;
            // todos viram uma mensagem única para o usuário, com o tipo para diagnóstico.
            throw new ConversaoException(
                $"o arquivo parece corrompido ou num formato inesperado ({e.GetType().Name}).", e);
        }
    }

    /// <summary>
    /// Converte e grava o .md ao lado do original (ou em <paramref name="pastaSaida"/>),
    /// sem nunca sobrescrever um arquivo existente.
    /// </summary>
    public static async Task<Resultado> ConverterAsync(
        string caminho, string? pastaSaida, CancellationToken ct = default)
    {
        try
        {
            var md = await ParaMarkdownAsync(caminho, ct).ConfigureAwait(false);
            ct.ThrowIfCancellationRequested();
            var pasta = string.IsNullOrWhiteSpace(pastaSaida)
                ? Path.GetDirectoryName(Path.GetFullPath(caminho)) ?? "."
                : pastaSaida;
            Directory.CreateDirectory(pasta);
            var destino = Arquivos.GravarSemSobrescrever(caminho, pasta, md);
            return new Resultado(caminho, destino, null);
        }
        catch (ConversaoException e)
        {
            return new Resultado(caminho, null, e.Message);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            return new Resultado(caminho, null, "não foi possível gravar o .md: " + e.Message);
        }
    }

    private static readonly Regex MuitasLinhasVazias = new(@"\n{3,}", RegexOptions.Compiled);
    private static readonly Regex EspacoNoFimDaLinha = new(@"[ \t]+\n", RegexOptions.Compiled);

    /// <summary>Quebras de linha \n, sem espaços sobrando e no máximo uma linha vazia seguida.</summary>
    internal static string Normalizar(string md)
    {
        var s = md.Replace("\r\n", "\n").Replace('\r', '\n');
        s = EspacoNoFimDaLinha.Replace(s, "\n");
        s = MuitasLinhasVazias.Replace(s, "\n\n").Trim('\n');
        return s.Length == 0 ? "" : s + "\n";
    }
}

/// <summary>Leitura e gravação de arquivos de texto.</summary>
internal static class Arquivos
{
    private const int TentativasDeNome = 10_000;
    private const int AmostraBinario = 8192;

    static Arquivos() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    /// <summary>
    /// Grava num temporário e renomeia para "nome.md", "nome (2).md"… sem sobrescrever.
    /// O temporário nunca fica para trás, mesmo se a gravação falhar.
    /// </summary>
    public static string GravarSemSobrescrever(string origem, string pasta, string conteudo)
    {
        var nome = Path.GetFileNameWithoutExtension(origem);
        var tmp = Path.Combine(pasta, $".{nome}.{Environment.ProcessId}.{Guid.NewGuid():N}.tmp");
        try
        {
            File.WriteAllText(tmp, conteudo, new UTF8Encoding(false));
            for (var n = 1; n <= TentativasDeNome; n++)
            {
                var destino = Path.Combine(pasta, n == 1 ? $"{nome}.md" : $"{nome} ({n}).md");
                if (File.Exists(destino))
                    continue;
                try
                {
                    File.Move(tmp, destino, overwrite: false);
                    return destino;
                }
                catch (IOException) when (File.Exists(destino))
                {
                    // Outro processo criou o mesmo nome entre a checagem e o Move: tenta o próximo.
                }
            }
            throw new IOException("não há nome livre para o arquivo .md.");
        }
        finally
        {
            try
            {
                File.Delete(tmp);
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException)
            {
                // Melhor esforço: um .tmp oculto que sobrou não deve esconder o erro original.
            }
        }
    }

    /// <summary>Lê texto em UTF-8 (com ou sem BOM), UTF-16 com BOM ou, se falhar, Windows-1252.</summary>
    /// <exception cref="ConversaoException">O conteúdo não parece texto.</exception>
    public static string LerTexto(string caminho)
    {
        var bytes = File.ReadAllBytes(caminho);
        string texto;
        if (bytes.AsSpan().StartsWith(new byte[] { 0xEF, 0xBB, 0xBF }))
            texto = Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
        else if (bytes.AsSpan().StartsWith(new byte[] { 0xFF, 0xFE }))
            texto = Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
        else if (bytes.AsSpan().StartsWith(new byte[] { 0xFE, 0xFF }))
            texto = Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2);
        else
        {
            try
            {
                texto = new UTF8Encoding(false, throwOnInvalidBytes: true).GetString(bytes);
            }
            catch (DecoderFallbackException)
            {
                texto = Encoding.GetEncoding(1252).GetString(bytes);
            }
        }

        if (PareceBinario(texto))
            throw new ConversaoException("o conteúdo não é texto (parece um arquivo binário renomeado).");
        return texto;
    }

    /// <summary>Verdadeiro se houver NUL ou mais de 10% de caracteres de controle no começo.</summary>
    public static bool PareceBinario(string texto)
    {
        var amostra = texto.AsSpan(0, Math.Min(texto.Length, AmostraBinario));
        var controles = 0;
        foreach (var c in amostra)
        {
            if (c == '\0')
                return true;
            if (char.IsControl(c) && c is not ('\n' or '\r' or '\t' or '\f'))
                controles++;
        }
        return controles > amostra.Length / 10;
    }
}

/// <summary>Montagem de Markdown.</summary>
internal static class Md
{
    public static string Celula(string? s) =>
        (s ?? "").Replace("\r\n", " ").Replace('\n', ' ').Replace('\r', ' ').Replace("|", "\\|").Trim();

    /// <summary>Tabela GFM; a primeira linha vira o cabeçalho.</summary>
    public static void Tabela(StringBuilder sb, IReadOnlyList<IReadOnlyList<string>> linhas)
    {
        if (linhas.Count == 0)
            return;
        var colunas = linhas.Max(l => l.Count);
        if (colunas == 0)
            return;

        void Linha(IReadOnlyList<string> l)
        {
            sb.Append('|');
            for (var i = 0; i < colunas; i++)
                sb.Append(' ').Append(i < l.Count ? Celula(l[i]) : "").Append(" |");
            sb.Append('\n');
        }

        Linha(linhas[0]);
        sb.Append('|');
        for (var i = 0; i < colunas; i++)
            sb.Append(" --- |");
        sb.Append('\n');
        for (var r = 1; r < linhas.Count; r++)
            Linha(linhas[r]);
        sb.Append('\n');
    }

    /// <summary>Bloco de código com cerca maior que qualquer sequência de crases do conteúdo.</summary>
    public static string BlocoDeCodigo(string conteudo, string linguagem)
    {
        var maior = 0;
        var atual = 0;
        foreach (var c in conteudo)
        {
            atual = c == '`' ? atual + 1 : 0;
            maior = Math.Max(maior, atual);
        }
        var cerca = new string('`', Math.Max(3, maior + 1));
        return $"{cerca}{linguagem}\n{conteudo.TrimEnd('\n', '\r')}\n{cerca}\n";
    }
}
