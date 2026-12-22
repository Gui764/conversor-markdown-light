using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace ConversorRapido.Core;

/// <summary>
/// Números nas mensagens: sempre no formato brasileiro (100.000), mesmo num Windows em outro idioma,
/// porque o texto das mensagens é em português.
/// </summary>
public static class Numeros
{
    private static readonly CultureInfo PtBr = CultureInfo.GetCultureInfo("pt-BR");

    public static string Milhares(long numero) => numero.ToString("N0", PtBr);
}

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
public static partial class Conversor
{
    public const long Megabyte = 1024L * 1024;

    /// <summary>Tamanho máximo do arquivo de entrada (binários: Office, PDF, imagens).</summary>
    public const long LimiteArquivo = 300 * Megabyte;

    /// <summary>Tamanho máximo para formatos de texto, que viram várias cópias na memória.</summary>
    public const long LimiteTexto = 50 * Megabyte;

    /// <summary>Tamanho máximo do Markdown gerado, em caracteres (protege contra "bombas" de saída).</summary>
    public const int LimiteSaida = 100_000_000;

    private const int ErroDeCompartilhamento = 32; // ERROR_SHARING_VIOLATION
    private const int ErroDeTrava = 33;            // ERROR_LOCK_VIOLATION

    private delegate Task<string> Funcao(string caminho, CancellationToken ct);

    private static Funcao Sincrono(Func<string, CancellationToken, string> f) => (c, ct) => Task.FromResult(f(c, ct));

    private static readonly Dictionary<string, Funcao> Tabela = new(StringComparer.OrdinalIgnoreCase)
    {
        [".docx"] = Sincrono(Word.Converter),
        [".xlsx"] = Sincrono(Excel.Converter),
        [".xls"] = Sincrono(ExcelAntigo.Converter),
        [".pptx"] = Sincrono(PowerPoint.Converter),
        [".pdf"] = Pdf.ConverterAsync,
        [".html"] = Sincrono(Html.Converter),
        [".htm"] = Sincrono(Html.Converter),
        [".csv"] = Sincrono(Csv.Converter),
        [".json"] = Sincrono(Texto.ConverterJson),
        [".xml"] = Sincrono((c, _) => Texto.ConverterCodigo(c, "xml")),
        [".txt"] = Sincrono(Texto.Converter),
        [".log"] = Sincrono(Texto.Converter),
        [".ipynb"] = Sincrono(Notebook.Converter),
        [".epub"] = Sincrono(Epub.Converter),
        [".msg"] = Sincrono(Email.Converter),
        [".zip"] = Compactado.ConverterAsync,
        [".png"] = Ocr.ConverterAsync,
        [".jpg"] = Ocr.ConverterAsync,
        [".jpeg"] = Ocr.ConverterAsync,
        [".bmp"] = Ocr.ConverterAsync,
        [".gif"] = Ocr.ConverterAsync,
        [".tif"] = Ocr.ConverterAsync,
        [".tiff"] = Ocr.ConverterAsync,
    };

    private static readonly HashSet<string> FormatosDeTexto =
        new(StringComparer.OrdinalIgnoreCase) { ".html", ".htm", ".csv", ".json", ".xml", ".txt", ".log", ".ipynb" };

    /// <summary>Extensões aceitas pela versão light (com o ponto, em minúsculas).</summary>
    public static IReadOnlyCollection<string> Extensoes => Tabela.Keys;

    public static bool Suportado(string caminho) => Tabela.ContainsKey(Path.GetExtension(caminho));

    /// <summary>Converte o arquivo e devolve o Markdown, sem gravar nada.</summary>
    /// <exception cref="ConversaoException">Arquivo ausente, grande demais, não suportado, ilegível ou sem texto.</exception>
    /// <exception cref="OperationCanceledException">O <paramref name="ct"/> foi cancelado.</exception>
    public static async Task<string> ParaMarkdownAsync(string caminho, CancellationToken ct = default)
    {
        var info = new FileInfo(caminho);
        if (!info.Exists)
            throw new ConversaoException(Directory.Exists(caminho)
                ? "isto é uma pasta, não um arquivo."
                : "o arquivo não existe mais.");
        if (!Tabela.TryGetValue(info.Extension, out var funcao))
            throw new ConversaoException(info.Extension.Length <= 1
                ? "arquivos sem extensão não são suportados."
                : $"o formato {info.Extension} ainda não é suportado na versão light.");
        if (info.Length > LimiteArquivo)
            throw new ConversaoException($"o arquivo passa do limite de {LimiteArquivo / Megabyte} MB.");
        if (FormatosDeTexto.Contains(info.Extension) && info.Length > LimiteTexto)
            throw new ConversaoException($"arquivos de texto passam do limite de {LimiteTexto / Megabyte} MB.");
        ct.ThrowIfCancellationRequested();

        string md;
        try
        {
            md = Normalizar(await funcao(info.FullName, ct).ConfigureAwait(false));
        }
        catch (Exception e) when (e is ConversaoException or OperationCanceledException)
        {
            throw;
        }
        catch (InsufficientExecutionStackException e)
        {
            throw new ConversaoException("a estrutura do arquivo é profunda demais para ler com segurança.", e);
        }
        catch (OutOfMemoryException e)
        {
            throw new ConversaoException("faltou memória: o arquivo é grande demais para a versão light.", e);
        }
        catch (IOException e) when ((e.HResult & 0xFFFF) is ErroDeCompartilhamento or ErroDeTrava)
        {
            throw new ConversaoException("o arquivo está aberto em outro programa; feche-o e tente de novo.", e);
        }
        catch (UnauthorizedAccessException e)
        {
            throw new ConversaoException("sem permissão para ler o arquivo.", e);
        }
        catch (IOException e)
        {
            throw new ConversaoException("não foi possível ler o arquivo: " + e.Message, e);
        }
        catch (Exception e)
        {
            // As bibliotecas de leitura lançam tipos variados para arquivos corrompidos;
            // todos viram uma mensagem simples. O tipo fica em InnerException para diagnóstico.
            throw new ConversaoException("o arquivo parece corrompido ou num formato inesperado.", e);
        }

        if (md.Length == 0)
            throw new ConversaoException("não há texto para converter (o arquivo está vazio ou só tem imagens).");
        if (md.Length > LimiteSaida)
            throw Md.SaidaGrandeDemais();
        return md;
    }

    /// <summary>
    /// Converte e grava o .md ao lado do original (ou em <paramref name="pastaSaida"/>),
    /// sem nunca sobrescrever um arquivo existente.
    /// </summary>
    /// <exception cref="OperationCanceledException">O <paramref name="ct"/> foi cancelado.</exception>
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
            // "dados.csv" e "dados.json" viram "dados.md" e "dados (json).md": dá para saber a origem.
            var rotulo = Path.GetExtension(caminho).TrimStart('.').ToLowerInvariant();
            var destino = GravarSemSobrescrever(Path.GetFileNameWithoutExtension(caminho), pasta, md, ".md", rotulo);
            return new Resultado(caminho, destino, null);
        }
        catch (ConversaoException e)
        {
            return new Resultado(caminho, null, e.Message);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            return new Resultado(caminho, null, "não foi possível gravar: " + e.Message);
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException)
        {
            return new Resultado(caminho, null, "caminho inválido: " + e.Message);
        }
    }

    /// <summary>
    /// Grava <paramref name="conteudo"/> em "nome.ext", "nome (2).ext"… dentro de <paramref name="pasta"/>
    /// (criada se preciso), sem sobrescrever. Devolve o caminho gravado.
    /// </summary>
    /// <exception cref="ArgumentException"><paramref name="nome"/> contém pasta ou caracteres inválidos.</exception>
    public static string GravarSemSobrescrever(
        string nome, string pasta, string conteudo, string extensao, string? rotulo = null)
    {
        // Impede "..\..\algo": o nome nunca pode sair da pasta escolhida.
        if (nome.Length == 0 || Path.GetFileName(nome) != nome || nome.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            throw new ArgumentException("nome de arquivo inválido.", nameof(nome));
        if (rotulo is not null && (rotulo.Length == 0 || rotulo.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0))
            rotulo = null;
        Directory.CreateDirectory(pasta);
        return Arquivos.GravarSemSobrescrever(nome, pasta, conteudo, extensao, rotulo);
    }

    [GeneratedRegex(@"\n{3,}")]
    private static partial Regex MuitasLinhasVazias();

    [GeneratedRegex(@"[ \t]+\n")]
    private static partial Regex EspacoNoFimDaLinha();

    /// <summary>Quebras de linha \n, sem espaços sobrando e no máximo uma linha vazia seguida.</summary>
    internal static string Normalizar(string md)
    {
        var s = md.Replace("\r\n", "\n").Replace('\r', '\n');
        s = EspacoNoFimDaLinha().Replace(s, "\n");
        s = MuitasLinhasVazias().Replace(s, "\n\n").Trim('\n');
        return s.Length == 0 ? "" : s + "\n";
    }
}

/// <summary>Leitura e gravação de arquivos de texto.</summary>
internal static class Arquivos
{
    private const int TentativasDeNome = 10_000;
    private const int AmostraBinario = 8192;
    private const int AmostraUtf16 = 4096;

    static Arquivos() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    /// <summary>
    /// Grava num temporário de nome curto e renomeia sem sobrescrever.
    /// O temporário nunca fica para trás, mesmo se a gravação falhar.
    /// </summary>
    public static string GravarSemSobrescrever(string nome, string pasta, string conteudo, string extensao, string? rotulo)
    {
        var tmp = Path.Combine(pasta, $".{Guid.NewGuid():N}.tmp");
        try
        {
            File.WriteAllText(tmp, conteudo, new UTF8Encoding(false));
            for (var n = 1; n <= TentativasDeNome; n++)
            {
                var destino = Path.Combine(pasta, NomeCandidato(nome, extensao, rotulo, n));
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
            throw new IOException("não há nome livre para o arquivo.");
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

    /// <summary>
    /// Sem rótulo: nome, nome (2), nome (3)… Com rótulo "json": nome, nome (json), nome (json 2)…
    /// </summary>
    internal static string NomeCandidato(string nome, string extensao, string? rotulo, int n) => (n, rotulo) switch
    {
        (1, _) => $"{nome}{extensao}",
        (_, null) => $"{nome} ({n}){extensao}",
        (2, _) => $"{nome} ({rotulo}){extensao}",
        _ => $"{nome} ({rotulo} {n - 1}){extensao}",
    };

    /// <summary>Lê texto em UTF-8 (com ou sem BOM), UTF-16 (com ou sem BOM) ou, se falhar, Windows-1252.</summary>
    /// <exception cref="ConversaoException">O conteúdo não parece texto.</exception>
    public static string LerTexto(string caminho) => DecodificarTexto(File.ReadAllBytes(caminho));

    /// <summary>Mesma detecção de <see cref="LerTexto"/>, para bytes que não vêm de um arquivo (ex.: dentro de um zip).</summary>
    /// <exception cref="ConversaoException">O conteúdo não parece texto.</exception>
    public static string DecodificarTexto(byte[] bytes)
    {
        var span = bytes.AsSpan();
        string texto;
        if (span.StartsWith(new byte[] { 0xEF, 0xBB, 0xBF }))
            texto = Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
        else if (span.StartsWith(new byte[] { 0xFF, 0xFE }))
            texto = Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
        else if (span.StartsWith(new byte[] { 0xFE, 0xFF }))
            texto = Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2);
        else if (Utf16SemBom(span) is { } utf16)
            texto = utf16.GetString(bytes);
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

    /// <summary>
    /// UTF-16 sem BOM (comum em exportações do Windows): texto latino tem um byte zero a cada dois.
    /// Devolve a codificação provável ou null.
    /// </summary>
    internal static Encoding? Utf16SemBom(ReadOnlySpan<byte> bytes)
    {
        var amostra = bytes[..(Math.Min(bytes.Length, AmostraUtf16) & ~1)];
        if (amostra.Length < 4)
            return null;
        int zerosPares = 0, zerosImpares = 0;
        for (var i = 0; i < amostra.Length; i += 2)
        {
            if (amostra[i] == 0) zerosPares++;
            if (amostra[i + 1] == 0) zerosImpares++;
        }
        var metade = amostra.Length / 2;
        if (zerosImpares > metade * 0.3 && zerosPares < metade * 0.05)
            return Encoding.Unicode;
        if (zerosPares > metade * 0.3 && zerosImpares < metade * 0.05)
            return Encoding.BigEndianUnicode;
        return null;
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

/// <summary>
/// Checagem de pacotes do Office (docx/xlsx/pptx) antes de abrir com o Open XML SDK:
/// senha/formato antigo, "zip bomb" e XML aninhado fundo demais (que derrubaria o processo
/// com StackOverflow, impossível de capturar).
/// </summary>
internal static class Pacote
{
    /// <summary>
    /// Soma máxima das partes XML descompactadas. Imagens e outros anexos não contam:
    /// o SDK nem as carrega, e um docx legítimo pode ter centenas de MB de fotos.
    /// </summary>
    public const long LimiteDescompactado = 200 * Conversor.Megabyte;
    public const int ProfundidadeMaxima = 256;

    /// <summary>
    /// Elementos XML no pacote inteiro. Um livro de mil páginas tem bem menos de 1 milhão;
    /// acima disso o SDK, que monta tudo na memória, passaria de 1 GB.
    /// </summary>
    public const int ElementosMaximos = 3_000_000;

    /// <summary>
    /// Elementos numa só linha de planilha (ou string compartilhada). O Excel tem no máximo 16.384
    /// colunas, com poucos elementos por célula: nenhuma planilha legítima chega perto disso.
    /// </summary>
    public const int ElementosPorLinha = 100_000;

    /// <summary>Teto total das partes lidas em fluxo, só contra uso absurdo de CPU.</summary>
    public const long ElementosEmFluxoMaximos = 100_000_000;
    private const long RazaoMaxima = 1000;
    private const long TamanhoParaChecarRazao = 10 * Conversor.Megabyte;
    private static readonly byte[] AssinaturaOle = [0xD0, 0xCF, 0x11, 0xE0];

    public static void Validar(string caminho, CancellationToken ct, long limite = LimiteDescompactado)
    {
        using var arquivo = File.OpenRead(caminho);
        Span<byte> cabecalho = stackalloc byte[4];
        if (arquivo.ReadAtLeast(cabecalho, 4, throwOnEndOfStream: false) == 4 && cabecalho.SequenceEqual(AssinaturaOle))
            throw new ConversaoException(
                Path.GetExtension(caminho).Equals(".xlsx", StringComparison.OrdinalIgnoreCase)
                    ? "o arquivo está protegido por senha ou é um .xls com a extensão trocada (renomeie para .xls)."
                    : "o arquivo está protegido por senha ou é do Office antigo (.doc/.ppt), que a versão light ainda não lê.");
        arquivo.Position = 0;

        ZipArchive zip;
        try
        {
            zip = new ZipArchive(arquivo, ZipArchiveMode.Read, leaveOpen: true);
        }
        catch (InvalidDataException e)
        {
            throw new ConversaoException("o arquivo parece corrompido (não é um pacote do Office válido).", e);
        }

        using (zip)
        {
            var xmls = zip.Entries.Where(EhXml).ToList();
            if (xmls.Count == 0)
                throw new ConversaoException("o arquivo parece corrompido (pacote do Office sem conteúdo).");

            // Só as partes XML importam: imagens e anexos (um BMP em branco comprime >1000:1) nem são lidos.
            ChecarZip(xmls, limite);

            var emFluxo = PartesLidasEmFluxo(zip, caminho, limite);
            var orcamento = new Orcamento(limite);
            foreach (var entrada in xmls)
            {
                ct.ThrowIfCancellationRequested();
                VerificarXml(entrada, orcamento, limite,
                    nivelDaUnidade: emFluxo.TryGetValue(entrada.FullName, out var nivel) ? nivel : null);
            }
        }
    }

    private const string TipoPlanilha = "/worksheet";
    private const string TipoStrings = "/sharedStrings";
    private const int RelacoesMaximas = 100_000;

    /// <summary>
    /// Partes que o conversor lê em fluxo, com o nível XML da unidade que vira árvore (linha da
    /// planilha = 2, string compartilhada = 1). Elas ficam isentas do teto total de elementos e
    /// têm teto por unidade (ElementosPorLinha); o total recusaria planilhas legítimas.
    /// O papel de uma parte vem dos relacionamentos (.rels), nunca do caminho no ZIP: o atacante
    /// escolhe o caminho, e uma parte de estilos ou um documento do Word guardados em
    /// "xl/worksheets/" seriam montados inteiros na memória. Por isso: só em .xlsx/.xlsm; só alvos
    /// do livro com tipo planilha ou strings; e nunca um caminho que algum .rels aponte com outro tipo.
    /// </summary>
    private static Dictionary<string, int> PartesLidasEmFluxo(ZipArchive zip, string caminho, long limite)
    {
        var resultado = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var extensao = Path.GetExtension(caminho);
        if (!extensao.Equals(".xlsx", StringComparison.OrdinalIgnoreCase)
            && !extensao.Equals(".xlsm", StringComparison.OrdinalIgnoreCase))
            return resultado;

        var orcamento = new Orcamento(limite);
        var relacoes = new List<(string Origem, string Tipo, string Alvo)>();
        foreach (var rels in zip.Entries.Where(e => e.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
            relacoes.AddRange(LerRelacoes(rels, orcamento, limite, relacoes.Count));

        var livro = relacoes.FirstOrDefault(r => r.Origem.Length == 0 && r.Tipo.EndsWith("/officeDocument", StringComparison.Ordinal)).Alvo;
        if (livro is null)
            return resultado;
        foreach (var (origem, tipo, alvo) in relacoes)
        {
            if (!origem.Equals(livro, StringComparison.OrdinalIgnoreCase) || alvo.Equals(livro, StringComparison.OrdinalIgnoreCase))
                continue;
            int? nivel = tipo.EndsWith(TipoPlanilha, StringComparison.Ordinal) ? 2
                : tipo.EndsWith(TipoStrings, StringComparison.Ordinal) ? 1
                : null;
            if (nivel is { } n)
                resultado[alvo] = resultado.TryGetValue(alvo, out var anterior) ? Math.Min(anterior, n) : n;
        }
        // Qualquer outro papel para o mesmo caminho (estilos, documento, etc.) cancela a isenção.
        foreach (var (_, tipo, alvo) in relacoes)
        {
            if (!tipo.EndsWith(TipoPlanilha, StringComparison.Ordinal) && !tipo.EndsWith(TipoStrings, StringComparison.Ordinal))
                resultado.Remove(alvo);
        }
        return resultado;
    }

    /// <summary>Lê um .rels: (parte de origem, tipo, alvo resolvido como caminho do ZIP).</summary>
    private static List<(string Origem, string Tipo, string Alvo)> LerRelacoes(
        ZipArchiveEntry rels, Orcamento orcamento, long limite, int jaLidas)
    {
        // "xl/_rels/workbook.xml.rels" descreve "xl/workbook.xml"; "_rels/.rels" descreve o pacote ("").
        var nome = rels.FullName;
        var pastaRels = nome.LastIndexOf("_rels/", StringComparison.OrdinalIgnoreCase);
        var pastaDaOrigem = pastaRels < 0 ? "" : nome[..pastaRels];
        var origem = pastaDaOrigem + Path.GetFileNameWithoutExtension(nome);
        var lista = new List<(string, string, string)>();
        var config = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CloseInput = true };
        try
        {
            using var leitor = XmlReader.Create(new FluxoLimitado(rels.Open(), orcamento, limite), config);
            while (leitor.Read())
            {
                if (leitor.NodeType != XmlNodeType.Element || leitor.LocalName != "Relationship")
                    continue;
                if (jaLidas + lista.Count >= RelacoesMaximas)
                    throw new ConversaoException("o arquivo parece adulterado (relacionamentos demais).");
                if (string.Equals(leitor.GetAttribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase))
                    continue;
                var tipo = leitor.GetAttribute("Type");
                var alvo = leitor.GetAttribute("Target");
                if (tipo is not null && alvo is not null)
                    lista.Add((origem, tipo, ResolverAlvo(pastaDaOrigem, alvo)));
            }
        }
        catch (XmlException e)
        {
            throw new ConversaoException("o arquivo parece corrompido (XML interno inválido).", e);
        }
        return lista;
    }

    /// <summary>Resolve o Target de um relacionamento (relativo ou "/absoluto", com "..") num caminho do ZIP.</summary>
    internal static string ResolverAlvo(string pastaDaOrigem, string alvo)
    {
        alvo = Uri.UnescapeDataString(alvo.Replace('\\', '/'));
        var partes = new List<string>();
        var completo = alvo.StartsWith('/') ? alvo : pastaDaOrigem + alvo;
        foreach (var p in completo.Split('/'))
        {
            if (p.Length == 0 || p == ".")
                continue;
            if (p == "..")
            {
                if (partes.Count > 0)
                    partes.RemoveAt(partes.Count - 1);
                continue;
            }
            partes.Add(p);
        }
        return string.Join('/', partes);
    }

    private static bool EhXml(ZipArchiveEntry e) =>
        e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
        || e.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Recusa "zip bombs" antes de descompactar: soma dos tamanhos declarados e razão de compressão
    /// das entradas grandes. O tamanho declarado pode mentir; quem lê ainda limita os bytes reais
    /// (<see cref="LerLimitado"/>).
    /// </summary>
    /// <exception cref="ConversaoException">O conteúdo passa de <paramref name="limite"/>.</exception>
    public static void ChecarZip(IEnumerable<ZipArchiveEntry> entradas, long limite)
    {
        long declarado = 0;
        foreach (var entrada in entradas)
        {
            declarado += entrada.Length;
            if (declarado > limite
                || (entrada.Length > TamanhoParaChecarRazao
                    && entrada.Length / Math.Max(1, entrada.CompressedLength) > RazaoMaxima))
                throw Grande(limite);
        }
    }

    /// <summary>Lê uma entrada do zip parando em <paramref name="maximo"/> bytes reais, mesmo se o cabeçalho mentir.</summary>
    /// <exception cref="ConversaoException">A entrada descompactada passa de <paramref name="maximo"/>.</exception>
    public static byte[] LerLimitado(ZipArchiveEntry entrada, long maximo)
    {
        using var origem = entrada.Open();
        using var destino = new MemoryStream();
        CopiarLimitado(origem, destino, maximo);
        return destino.ToArray();
    }

    /// <summary>Copia no máximo <paramref name="maximo"/> bytes; passou disso, é "zip bomb".</summary>
    public static long CopiarLimitado(Stream origem, Stream destino, long maximo, CancellationToken ct = default)
    {
        var buffer = new byte[81920];
        long total = 0;
        int lidos;
        while ((lidos = origem.Read(buffer, 0, buffer.Length)) > 0)
        {
            ct.ThrowIfCancellationRequested();
            total += lidos;
            if (total > maximo)
                throw Grande(maximo);
            destino.Write(buffer, 0, lidos);
        }
        return total;
    }

    internal static ConversaoException Grande(long limite) =>
        new($"o conteúdo descompactado passa de {limite / Conversor.Megabyte} MB (possível \"zip bomb\").");

    /// <param name="nivelDaUnidade">
    /// null: parte montada inteira na memória (teto total de elementos). Com valor: parte lida em
    /// fluxo; um elemento nesse nível (ou acima) começa uma unidade nova, com teto próprio.
    /// </param>
    private static void VerificarXml(ZipArchiveEntry entrada, Orcamento orcamento, long limite, int? nivelDaUnidade)
    {
        var config = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            IgnoreComments = true,
            IgnoreWhitespace = true,
            CloseInput = true,
        };
        try
        {
            using var leitor = XmlReader.Create(new FluxoLimitado(entrada.Open(), orcamento, limite), config);
            long naLinha = 0, emFluxo = 0;
            while (leitor.Read())
            {
                if (leitor.NodeType != XmlNodeType.Element)
                    continue;
                if (leitor.Depth > ProfundidadeMaxima)
                    throw new ConversaoException("a estrutura do arquivo é profunda demais para ler com segurança.");
                if (nivelDaUnidade is null)
                {
                    if (++orcamento.Elementos > ElementosMaximos)
                        throw new ConversaoException(
                            $"o documento é grande demais para a versão light (mais de {Numeros.Milhares(ElementosMaximos)} elementos).");
                    continue;
                }
                // Planilha: <worksheet>(0) <sheetData>(1) <row>(2). Strings: <sst>(0) <si>(1).
                // Cada elemento nesses níveis começa uma unidade nova, que é o que vira árvore.
                if (leitor.Depth <= nivelDaUnidade)
                    naLinha = 0;
                if (++naLinha > ElementosPorLinha)
                    throw new ConversaoException(
                        $"uma linha da planilha tem mais de {Numeros.Milhares(ElementosPorLinha)} elementos; o arquivo parece adulterado.");
                if (++emFluxo > ElementosEmFluxoMaximos)
                    throw new ConversaoException("a planilha é grande demais para a versão light.");
            }
        }
        catch (XmlException e)
        {
            throw new ConversaoException("o arquivo parece corrompido (XML interno inválido).", e);
        }
        catch (InvalidDataException e)
        {
            throw new ConversaoException("o arquivo parece corrompido (compactação inválida).", e);
        }
    }

    private sealed class Orcamento(long restante)
    {
        public long Restante { get; set; } = restante;
        public int Elementos { get; set; }
    }

    /// <summary>Conta os bytes realmente descompactados: o tamanho declarado no zip pode mentir.</summary>
    private sealed class FluxoLimitado(Stream interno, Orcamento orcamento, long limite) : Stream
    {
        public override int Read(byte[] buffer, int offset, int count) => Contar(interno.Read(buffer, offset, count));
        public override int Read(Span<byte> buffer) => Contar(interno.Read(buffer));

        private int Contar(int lidos)
        {
            orcamento.Restante -= lidos;
            if (orcamento.Restante < 0)
                throw Grande(limite);
            return lidos;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                interno.Dispose();
            base.Dispose(disposing);
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}

/// <summary>Montagem de Markdown.</summary>
internal static class Md
{
    public static ConversaoException SaidaGrandeDemais() =>
        new($"o resultado ficou grande demais (mais de {Conversor.LimiteSaida / 1_000_000} milhões de caracteres).");

    /// <summary>Interrompe a montagem assim que o Markdown passa do limite, antes de esgotar a memória.</summary>
    public static void VerificarTamanho(StringBuilder sb)
    {
        if (sb.Length > Conversor.LimiteSaida)
            throw SaidaGrandeDemais();
    }

    /// <summary>
    /// Texto de célula numa linha só, com "|" escapado. Um "|" que já vem escapado (precedido por
    /// número ímpar de "\", caso do texto que passou por <see cref="Escapar"/>) não é escapado de novo:
    /// "\\|" quebraria a tabela.
    /// </summary>
    public static string Celula(string? s)
    {
        var texto = (s ?? "").Replace("\r\n", " ").Replace('\n', ' ').Replace('\r', ' ');
        var sb = new StringBuilder(texto.Length + 8);
        var barras = 0;
        foreach (var c in texto)
        {
            if (c == '|' && barras % 2 == 0)
                sb.Append('\\');
            barras = c == '\\' ? barras + 1 : 0;
            sb.Append(c);
        }
        return sb.ToString().Trim();
    }

    /// <summary>
    /// Escapa o que o Markdown interpretaria: "2*3*4" não vira itálico e "- item" num parágrafo
    /// não vira lista. O "_" dentro de palavras (snake_case) fica como está, pois não forma ênfase.
    /// </summary>
    public static string Escapar(string texto)
    {
        var sb = new StringBuilder(texto.Length + 8);
        for (var i = 0; i < texto.Length; i++)
        {
            var c = texto[i];
            var inicioDeLinha = i == 0 || texto[i - 1] == '\n';
            var dentroDePalavra = c == '_' && i > 0 && i + 1 < texto.Length
                                  && char.IsLetterOrDigit(texto[i - 1]) && char.IsLetterOrDigit(texto[i + 1]);
            if (c is '\\' or '*' or '`' or '[' or ']' or '<' or '|'
                || (c == '_' && !dentroDePalavra)
                || (inicioDeLinha && c is '#' or '>' or '-' or '+'))
                sb.Append('\\');
            else if (inicioDeLinha && char.IsAsciiDigit(c) && ListaNumerada(texto, i))
            {
                // "1. texto" no começo da linha viraria lista: escapa o ponto ("1\. texto").
                var fim = i;
                while (fim < texto.Length && char.IsAsciiDigit(texto[fim]))
                    fim++;
                sb.Append(texto, i, fim - i).Append('\\');
                i = fim - 1;
                continue;
            }
            sb.Append(c);
        }
        return sb.ToString();
    }

    private static bool ListaNumerada(string texto, int inicio)
    {
        var i = inicio;
        while (i < texto.Length && char.IsAsciiDigit(texto[i]))
            i++;
        return i < texto.Length && texto[i] is '.' or ')' && (i + 1 == texto.Length || texto[i + 1] == ' ');
    }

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
            VerificarTamanho(sb);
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
