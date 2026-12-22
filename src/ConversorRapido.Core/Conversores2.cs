using System.Buffers.Binary;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using ExcelDataReader;
using ExcelDataReader.Exceptions;
using OpenMcdf;

namespace ConversorRapido.Core;

/// <summary>Notebook do Jupyter (.ipynb): células de texto como estão e células de código em blocos.</summary>
internal static class Notebook
{
    public static string Converter(string caminho, CancellationToken ct)
    {
        JsonDocument doc;
        try
        {
            // Profundidade máxima padrão (64): um notebook de verdade fica bem abaixo disso.
            doc = JsonDocument.Parse(Arquivos.LerTexto(caminho));
        }
        catch (JsonException e)
        {
            throw new ConversaoException("o arquivo não é um notebook válido (o JSON tem erros).", e);
        }

        using (doc)
        {
            var raiz = doc.RootElement;
            if (raiz.ValueKind != JsonValueKind.Object
                || !raiz.TryGetProperty("cells", out var celulas) || celulas.ValueKind != JsonValueKind.Array)
                throw new ConversaoException("o arquivo não é um notebook do Jupyter (não tem a lista de células).");

            var linguagem = Linguagem(raiz);
            var sb = new StringBuilder();
            foreach (var celula in celulas.EnumerateArray())
            {
                ct.ThrowIfCancellationRequested();
                if (celula.ValueKind != JsonValueKind.Object)
                    continue;
                var fonte = Fonte(celula);
                if (string.IsNullOrWhiteSpace(fonte))
                    continue;
                var tipo = Texto(celula, "cell_type");
                if (tipo == "markdown")
                    sb.Append(fonte.TrimEnd()).Append("\n\n");
                else
                    sb.Append(Md.BlocoDeCodigo(fonte, tipo == "code" ? linguagem : "")).Append('\n');
                Md.VerificarTamanho(sb);
            }
            return sb.ToString();
        }
    }

    /// <summary>Linguagem dos blocos de código: a do kernel, senão a do notebook, senão Python.</summary>
    private static string Linguagem(JsonElement raiz)
    {
        if (raiz.TryGetProperty("metadata", out var meta) && meta.ValueKind == JsonValueKind.Object)
        {
            foreach (var (objeto, campo) in new[] { ("kernelspec", "language"), ("language_info", "name") })
            {
                if (meta.TryGetProperty(objeto, out var o) && o.ValueKind == JsonValueKind.Object
                    && Texto(o, campo) is { Length: > 0 and <= 30 } nome
                    && nome.All(c => char.IsAsciiLetterOrDigit(c) || c is '+' or '#' or '-' or '_'))
                    return nome.ToLowerInvariant();
            }
        }
        return "python";
    }

    /// <summary>"source" pode ser uma string ou uma lista de linhas (que já trazem o "\n").</summary>
    private static string Fonte(JsonElement celula)
    {
        if (!celula.TryGetProperty("source", out var fonte))
            return "";
        return fonte.ValueKind switch
        {
            JsonValueKind.String => fonte.GetString() ?? "",
            JsonValueKind.Array => string.Concat(fonte.EnumerateArray()
                .Where(l => l.ValueKind == JsonValueKind.String).Select(l => l.GetString())),
            _ => "",
        };
    }

    private static string Texto(JsonElement objeto, string campo) =>
        objeto.TryGetProperty(campo, out var valor) && valor.ValueKind == JsonValueKind.String
            ? valor.GetString() ?? ""
            : "";
}

/// <summary>Livro digital (.epub): título, autor e idioma no topo, depois os capítulos na ordem de leitura.</summary>
internal static partial class Epub
{
    /// <summary>Soma máxima dos capítulos descompactados.</summary>
    public const long LimiteCapitulos = Conversor.LimiteTexto;

    /// <summary>Tamanho máximo do container.xml e do .opf (metadados, nunca chegam perto disso).</summary>
    private const long LimiteMetadados = 10 * Conversor.Megabyte;

    private const int CapitulosMaximos = 10_000;

    private static readonly XNamespace Dc = "http://purl.org/dc/elements/1.1/";

    // O <head> traz <title> e estilos, que não são conteúdo do capítulo.
    [GeneratedRegex(@"<head(\s[^>]*)?>.*?(</head\s*>|$)", RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.NonBacktracking)]
    private static partial Regex Cabecalho();

    public static string Converter(string caminho, CancellationToken ct)
    {
        using var arquivo = File.OpenRead(caminho);
        ZipArchive zip;
        try
        {
            zip = new ZipArchive(arquivo, ZipArchiveMode.Read);
        }
        catch (InvalidDataException e)
        {
            throw new ConversaoException("o arquivo não é um EPUB válido (não é um pacote zip).", e);
        }

        using (zip)
        {
            var container = Entrada(zip, "META-INF/container.xml")
                ?? throw new ConversaoException("o arquivo não é um EPUB válido (falta o META-INF/container.xml).");
            var caminhoOpf = LerXml(container).Descendants()
                .FirstOrDefault(e => e.Name.LocalName == "rootfile")?.Attribute("full-path")?.Value;
            var opf = caminhoOpf is null ? null : Entrada(zip, caminhoOpf);
            if (opf is null)
                throw new ConversaoException("o arquivo não é um EPUB válido (não foi possível achar o índice do livro).");

            var pacote = LerXml(opf);
            var pastaOpf = caminhoOpf!.Contains('/') ? caminhoOpf[..(caminhoOpf.LastIndexOf('/') + 1)] : "";
            var itens = pacote.Descendants().Where(e => e.Name.LocalName == "item")
                .Select(e => (Id: e.Attribute("id")?.Value, Href: e.Attribute("href")?.Value))
                .Where(i => i.Id is not null && i.Href is not null)
                .GroupBy(i => i.Id!).ToDictionary(g => g.Key, g => g.First().Href!);
            var capitulos = pacote.Descendants().Where(e => e.Name.LocalName == "itemref")
                .Select(e => e.Attribute("idref")?.Value)
                .Where(id => id is not null && itens.ContainsKey(id))
                .Select(id => Entrada(zip, Resolver(pastaOpf, itens[id!])))
                .OfType<ZipArchiveEntry>()
                .Distinct()
                .Take(CapitulosMaximos)
                .ToList();
            Pacote.ChecarZip(capitulos, LimiteCapitulos);

            var sb = new StringBuilder();
            Cabecalho(sb, pacote);
            var restante = LimiteCapitulos;
            foreach (var capitulo in capitulos)
            {
                ct.ThrowIfCancellationRequested();
                byte[] bytes;
                try
                {
                    bytes = Pacote.LerLimitado(capitulo, restante);
                }
                catch (ConversaoException)
                {
                    throw Pacote.Grande(LimiteCapitulos);
                }
                restante -= bytes.Length;
                var html = Cabecalho().Replace(Arquivos.DecodificarTexto(bytes), "");
                var md = Html.ConverterTexto(html, ct).Trim();
                if (md.Length > 0)
                    sb.Append(md).Append("\n\n");
                Md.VerificarTamanho(sb);
            }
            return sb.ToString();
        }
    }

    private static void Cabecalho(StringBuilder sb, XDocument pacote)
    {
        string? Primeiro(string nome) => pacote.Descendants(Dc + nome)
            .Select(e => e.Value.Trim()).FirstOrDefault(v => v.Length > 0);
        var autores = pacote.Descendants(Dc + "creator").Select(e => e.Value.Trim()).Where(v => v.Length > 0).Distinct().ToList();

        if (Primeiro("title") is { } titulo)
            sb.Append("# ").Append(Md.Escapar(titulo)).Append("\n\n");
        if (autores.Count > 0)
            sb.Append(autores.Count == 1 ? "**Autor:** " : "**Autores:** ").Append(Md.Escapar(string.Join(", ", autores))).Append("\n\n");
        if (Primeiro("language") is { } idioma)
            sb.Append("**Idioma:** ").Append(Md.Escapar(idioma)).Append("\n\n");
    }

    /// <summary>XML do pacote sem DTD nem entidades externas: nada de "billion laughs" nem leitura de arquivos.</summary>
    private static XDocument LerXml(ZipArchiveEntry entrada)
    {
        var bytes = Pacote.LerLimitado(entrada, LimiteMetadados);
        var config = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Ignore,
            XmlResolver = null,
            MaxCharactersFromEntities = 0,
            MaxCharactersInDocument = LimiteMetadados,
        };
        try
        {
            using var leitor = XmlReader.Create(new MemoryStream(bytes), config);
            return XDocument.Load(leitor);
        }
        catch (XmlException e)
        {
            throw new ConversaoException("o arquivo não é um EPUB válido (o índice do livro tem erros).", e);
        }
    }

    /// <summary>Junta a pasta do .opf com um href relativo, sem nunca sair da raiz do zip.</summary>
    internal static string Resolver(string pasta, string href)
    {
        var semAncora = href.Split('#')[0];
        var partes = new List<string>();
        foreach (var parte in (pasta + Uri.UnescapeDataString(semAncora)).Replace('\\', '/').Split('/'))
        {
            if (parte is "" or ".")
                continue;
            if (parte == "..")
            {
                if (partes.Count > 0)
                    partes.RemoveAt(partes.Count - 1);
                continue;
            }
            partes.Add(parte);
        }
        return string.Join('/', partes);
    }

    private static ZipArchiveEntry? Entrada(ZipArchive zip, string caminho) =>
        zip.GetEntry(caminho)
        ?? zip.Entries.FirstOrDefault(e => e.FullName.Equals(caminho, StringComparison.OrdinalIgnoreCase));
}

/// <summary>
/// Arquivo compactado (.zip): cada arquivo suportado de dentro é convertido e entra com o caminho como título.
/// As entradas são extraídas para uma pasta temporária com nomes próprios ("0.docx", "1.csv"…): o nome
/// que vem no zip nunca vira caminho no disco, então "..\..\algo" não escapa da pasta.
/// </summary>
internal static class Compactado
{
    public const int ArquivosMaximos = 1000;

    /// <summary>Soma máxima do que é descompactado para converter.</summary>
    public const long LimiteDescompactado = Conversor.LimiteArquivo;

    private static readonly HashSet<string> Lixo = new(StringComparer.OrdinalIgnoreCase) { "desktop.ini", "thumbs.db", ".ds_store" };

    public static async Task<string> ConverterAsync(string caminho, CancellationToken ct)
    {
        using var arquivo = File.OpenRead(caminho);
        ZipArchive zip;
        try
        {
            zip = new ZipArchive(arquivo, ZipArchiveMode.Read);
        }
        catch (InvalidDataException e)
        {
            throw new ConversaoException("o arquivo .zip parece corrompido.", e);
        }

        using (zip)
        {
            var paraConverter = new List<ZipArchiveEntry>();
            var ignorados = new List<string>();
            foreach (var entrada in zip.Entries)
            {
                if (entrada.Name.Length == 0)
                    continue;
                if (Suspeito(entrada.FullName))
                {
                    ignorados.Add($"{entrada.FullName} (caminho suspeito, que tenta sair da pasta)");
                    continue;
                }
                if (Escondido(entrada.FullName))
                    continue;
                var extensao = Path.GetExtension(entrada.Name);
                if (extensao.Equals(".zip", StringComparison.OrdinalIgnoreCase))
                    ignorados.Add($"{entrada.FullName} (.zip dentro de .zip não é aberto)");
                else if (!Conversor.Suportado(entrada.Name))
                    ignorados.Add($"{entrada.FullName} (formato não suportado)");
                else if (paraConverter.Count >= ArquivosMaximos)
                    ignorados.Add($"{entrada.FullName} (passou do limite de {Numeros.Milhares(ArquivosMaximos)} arquivos)");
                else
                    paraConverter.Add(entrada);
            }
            Pacote.ChecarZip(paraConverter, LimiteDescompactado);

            var sb = new StringBuilder();
            var pasta = Directory.CreateTempSubdirectory("conversor-light-zip-").FullName;
            try
            {
                var restante = LimiteDescompactado;
                for (var i = 0; i < paraConverter.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    var entrada = paraConverter[i];
                    sb.Append("## ").Append(Md.Escapar(entrada.FullName)).Append("\n\n");
                    var temporario = Path.Combine(pasta, i.ToString(CultureInfo.InvariantCulture) + Path.GetExtension(entrada.Name).ToLowerInvariant());
                    try
                    {
                        restante -= Extrair(entrada, temporario, restante, ct);
                        var md = await Conversor.ParaMarkdownAsync(temporario, ct).ConfigureAwait(false);
                        sb.Append(md.TrimEnd()).Append("\n\n");
                    }
                    catch (ConversaoException e) when (!e.Message.Contains("zip bomb", StringComparison.Ordinal))
                    {
                        sb.Append("*(não convertido: ").Append(Md.Escapar(e.Message)).Append(")*\n\n");
                    }
                    finally
                    {
                        File.Delete(temporario);
                    }
                    Md.VerificarTamanho(sb);
                }
            }
            finally
            {
                ApagarPasta(pasta);
            }

            if (ignorados.Count > 0)
            {
                sb.Append("## Arquivos ignorados\n\n");
                foreach (var nome in ignorados)
                    sb.Append("- ").Append(Md.Escapar(nome)).Append('\n');
            }
            return sb.ToString();
        }
    }

    /// <summary>Copia a entrada para o disco limitando os bytes reais. Devolve quantos bytes gravou.</summary>
    private static long Extrair(ZipArchiveEntry entrada, string destino, long maximo, CancellationToken ct)
    {
        try
        {
            using var origem = entrada.Open();
            using var saida = File.Create(destino);
            return Pacote.CopiarLimitado(origem, saida, maximo, ct);
        }
        catch (ConversaoException)
        {
            throw Pacote.Grande(LimiteDescompactado);
        }
        catch (InvalidDataException e)
        {
            throw new ConversaoException("o arquivo dentro do .zip está protegido por senha ou usa uma compressão não suportada.", e);
        }
    }

    /// <summary>"..", caminho absoluto ou com unidade: nunca é extraído com esse nome, mas é avisado.</summary>
    private static bool Suspeito(string caminho)
    {
        var normal = caminho.Replace('\\', '/');
        return normal.StartsWith('/') || normal.Contains(':') || normal.Split('/').Contains("..");
    }

    /// <summary>Pastas de sistema (__MACOSX), arquivos ocultos (".algo"), temporários do Office ("~$") e lixo do Windows.</summary>
    private static bool Escondido(string caminho)
    {
        var partes = caminho.Replace('\\', '/').Split('/', StringSplitOptions.RemoveEmptyEntries);
        return partes.Length == 0
               || partes.Any(p => p.StartsWith('.') || p.Equals("__MACOSX", StringComparison.OrdinalIgnoreCase))
               || partes[^1].StartsWith("~$", StringComparison.Ordinal)
               || Lixo.Contains(partes[^1]);
    }

    private static void ApagarPasta(string pasta)
    {
        try
        {
            Directory.Delete(pasta, recursive: true);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            // Melhor esforço: a pasta fica no %TEMP%, que o Windows limpa.
        }
    }
}

/// <summary>E-mail do Outlook (.msg): remetente, destinatários, data, assunto, corpo e nomes dos anexos.</summary>
internal static class Email
{
    private const int AnexosMaximos = 1000;

    // Propriedades MAPI (MS-OXPROPS). Strings ficam em streams "__substg1.0_IIIITTTT".
    private const ushort Assunto = 0x0037;
    private const ushort NomeDoRemetente = 0x0C1A;
    private const ushort EmailDoRemetente = 0x0C1F;
    private const ushort EmailSmtpDoRemetente = 0x5D01;
    private const ushort ExibirPara = 0x0E04;
    private const ushort ExibirCc = 0x0E03;
    private const ushort Corpo = 0x1000;
    private const ushort CorpoHtml = 0x1013;
    private const ushort NomeLongoDoAnexo = 0x3707;
    private const ushort NomeDoAnexo = 0x3704;
    private const ushort NomeDeExibicaoDoAnexo = 0x3001;

    // Propriedades de tamanho fixo ficam no stream "__properties_version1.0".
    private const ushort DataDeEnvio = 0x0039;
    private const ushort DataDeEntrega = 0x0E06;
    private const ushort CodigoDePaginaInternet = 0x3FDE;
    private const ushort CodigoDePaginaDaMensagem = 0x3FFD;

    private const ushort TipoUnicode = 0x001F;
    private const ushort TipoAnsi = 0x001E;
    private const ushort TipoBinario = 0x0102;
    private const ushort TipoInteiro = 0x0003;
    private const ushort TipoData = 0x0040;

    private const string Propriedades = "__properties_version1.0";
    private const int CabecalhoDaMensagem = 32;

    static Email() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    public static string Converter(string caminho, CancellationToken ct)
    {
        RootStorage raiz;
        try
        {
            raiz = RootStorage.OpenRead(caminho);
        }
        catch (OpenMcdf.FileFormatException e)
        {
            throw new ConversaoException("o arquivo não é um e-mail do Outlook válido.", e);
        }

        using (raiz)
        {
            if (!raiz.EnumerateEntries().Any(e => e.Name.StartsWith("__substg1.0_", StringComparison.Ordinal)))
                throw new ConversaoException("o arquivo não é um e-mail do Outlook válido (não tem as propriedades da mensagem).");
            var fixas = LerFixas(raiz, CabecalhoDaMensagem);
            var codigo = Inteiro(fixas, CodigoDePaginaInternet) ?? Inteiro(fixas, CodigoDePaginaDaMensagem);
            var ansi = CodificacaoAnsi(codigo);

            var sb = new StringBuilder();
            var assunto = Texto(raiz, Assunto, ansi);
            sb.Append("# ").Append(Md.Escapar(string.IsNullOrWhiteSpace(assunto) ? "(sem assunto)" : assunto.Trim())).Append("\n\n");

            var nome = Texto(raiz, NomeDoRemetente, ansi)?.Trim();
            var endereco = (Texto(raiz, EmailSmtpDoRemetente, ansi) ?? Texto(raiz, EmailDoRemetente, ansi))?.Trim();
            var de = (nome, endereco) switch
            {
                ({ Length: > 0 }, { Length: > 0 }) when !nome.Equals(endereco, StringComparison.OrdinalIgnoreCase) && endereco.Contains('@')
                    => $"{nome} <{endereco}>",
                ({ Length: > 0 }, _) => nome,
                _ => endereco,
            };
            var data = Data(fixas, DataDeEnvio) ?? Data(fixas, DataDeEntrega);
            var linhas = new List<IReadOnlyList<string>> { new[] { "Campo", "Valor" } };
            void Linha(string campo, string? valor)
            {
                if (!string.IsNullOrWhiteSpace(valor))
                    linhas.Add(new[] { campo, Md.Escapar(valor.Trim()) });
            }
            Linha("De", de);
            Linha("Para", Texto(raiz, ExibirPara, ansi));
            Linha("Cc", Texto(raiz, ExibirCc, ansi));
            Linha("Data", data?.ToLocalTime().ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture));
            if (linhas.Count > 1)
                Md.Tabela(sb, linhas);

            ct.ThrowIfCancellationRequested();
            var corpo = Texto(raiz, Corpo, ansi);
            if (string.IsNullOrWhiteSpace(corpo) && Bytes(raiz, CorpoHtml) is { } html)
                corpo = Html.ConverterTexto(DecodificarHtml(html, codigo), ct);
            if (!string.IsNullOrWhiteSpace(corpo))
                sb.Append(corpo.Replace("\r\n", "\n").Trim()).Append("\n\n");
            Md.VerificarTamanho(sb);

            var anexos = Anexos(raiz, ansi);
            if (anexos.Count > 0)
            {
                sb.Append("## Anexos\n\n");
                foreach (var anexo in anexos)
                    sb.Append("- ").Append(Md.Escapar(anexo)).Append('\n');
            }
            return sb.ToString();
        }
    }

    private static List<string> Anexos(Storage raiz, Encoding ansi)
    {
        var nomes = new List<string>();
        foreach (var entrada in raiz.EnumerateEntries()
                     .Where(e => e.Type == EntryType.Storage && e.Name.StartsWith("__attach_version1.0_", StringComparison.Ordinal))
                     .OrderBy(e => e.Name, StringComparer.Ordinal)
                     .Take(AnexosMaximos))
        {
            var anexo = raiz.OpenStorage(entrada.Name);
            var nome = Texto(anexo, NomeLongoDoAnexo, ansi) ?? Texto(anexo, NomeDeExibicaoDoAnexo, ansi) ?? Texto(anexo, NomeDoAnexo, ansi);
            nomes.Add(string.IsNullOrWhiteSpace(nome) ? "(anexo sem nome)" : nome.Trim());
        }
        return nomes;
    }

    /// <summary>String MAPI: Unicode (001F) ou, em mensagens antigas, ANSI (001E) na code page da mensagem.</summary>
    private static string? Texto(Storage pasta, ushort id, Encoding ansi)
    {
        if (Ler(pasta, id, TipoUnicode) is { } unicode)
            return Encoding.Unicode.GetString(unicode).TrimEnd('\0');
        if (Ler(pasta, id, TipoAnsi) is { } bytes)
            return ansi.GetString(bytes).TrimEnd('\0');
        return null;
    }

    private static byte[]? Bytes(Storage pasta, ushort id) =>
        Ler(pasta, id, TipoBinario) ?? Ler(pasta, id, TipoAnsi) ?? (Ler(pasta, id, TipoUnicode) is { } u
            ? Encoding.UTF8.GetBytes(Encoding.Unicode.GetString(u).TrimEnd('\0'))
            : null);

    private static byte[]? Ler(Storage pasta, ushort id, ushort tipo)
    {
        if (!pasta.TryOpenStream($"__substg1.0_{id:X4}{tipo:X4}", out var fluxo))
            return null;
        using (fluxo)
        {
            if (fluxo.Length > Conversor.LimiteArquivo)
                throw new ConversaoException("uma parte do e-mail é grande demais.");
            var bytes = new byte[fluxo.Length];
            fluxo.ReadExactly(bytes);
            return bytes;
        }
    }

    /// <summary>Propriedades de tamanho fixo: entradas de 16 bytes (tag, flags, valor) depois do cabeçalho.</summary>
    private static Dictionary<uint, long> LerFixas(Storage pasta, int cabecalho)
    {
        var resultado = new Dictionary<uint, long>();
        if (!pasta.TryOpenStream(Propriedades, out var fluxo))
            return resultado;
        using (fluxo)
        {
            if (fluxo.Length > 16 * 100_000 + cabecalho)
                return resultado;
            var bytes = new byte[fluxo.Length];
            fluxo.ReadExactly(bytes);
            for (var i = cabecalho; i + 16 <= bytes.Length; i += 16)
            {
                var tag = BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(i));
                resultado[tag] = BinaryPrimitives.ReadInt64LittleEndian(bytes.AsSpan(i + 8));
            }
        }
        return resultado;
    }

    private static int? Inteiro(Dictionary<uint, long> fixas, ushort id) =>
        fixas.TryGetValue(((uint)id << 16) | TipoInteiro, out var valor) ? (int)valor : null;

    private static DateTime? Data(Dictionary<uint, long> fixas, ushort id)
    {
        if (!fixas.TryGetValue(((uint)id << 16) | TipoData, out var valor) || valor <= 0)
            return null;
        try
        {
            return DateTime.FromFileTimeUtc(valor);
        }
        catch (ArgumentOutOfRangeException)
        {
            return null;
        }
    }

    private static Encoding CodificacaoAnsi(int? codigo)
    {
        if (codigo is > 0 and not 1200 and not 1201)
        {
            try
            {
                return Encoding.GetEncoding(codigo.Value);
            }
            catch (Exception e) when (e is ArgumentException or NotSupportedException)
            {
                // Code page desconhecida: cai no padrão do Windows ocidental.
            }
        }
        return Encoding.GetEncoding(1252);
    }

    private static string DecodificarHtml(byte[] html, int? codigo)
    {
        if (codigo == 65001 || codigo is null)
            return Arquivos.DecodificarTexto(html);
        return CodificacaoAnsi(codigo).GetString(html);
    }
}

/// <summary>Excel antigo (.xls, 97–2003): mesma saída do .xlsx, uma seção por planilha com tabela.</summary>
internal static class ExcelAntigo
{
    private static readonly byte[] AssinaturaZip = [0x50, 0x4B];

    static ExcelAntigo() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    public static string Converter(string caminho, CancellationToken ct)
    {
        // Um .xlsx renomeado para .xls é comum: vai para o conversor de .xlsx.
        if (ComecaComZip(caminho))
            return Excel.Converter(caminho, ct);

        using var arquivo = File.OpenRead(caminho);
        IExcelDataReader leitor;
        try
        {
            leitor = ExcelReaderFactory.CreateBinaryReader(arquivo, new ExcelReaderConfiguration
            {
                FallbackEncoding = Encoding.GetEncoding(1252),
            });
        }
        catch (InvalidPasswordException e)
        {
            throw new ConversaoException("a planilha está protegida por senha.", e);
        }
        catch (Exception e) when (e is HeaderException or CompoundDocumentException or ExcelReaderException)
        {
            throw new ConversaoException("o arquivo não é uma planilha .xls válida.", e);
        }

        using (leitor)
        {
            var sb = new StringBuilder();
            var celulas = 0;
            do
            {
                sb.Append("## ").Append(Md.Escapar(string.IsNullOrWhiteSpace(leitor.Name) ? "Planilha" : leitor.Name)).Append("\n\n");
                var linhas = new List<IReadOnlyList<string>>();
                var cortou = false;
                while (leitor.Read())
                {
                    ct.ThrowIfCancellationRequested();
                    var colunas = Math.Min(leitor.FieldCount, Excel.ColunasMaximas);
                    cortou |= leitor.FieldCount > Excel.ColunasMaximas;
                    var valores = new string[colunas];
                    for (var i = 0; i < colunas; i++)
                        valores[i] = Valor(leitor.GetValue(i));
                    celulas += colunas;
                    if (celulas > Excel.CelulasMaximas)
                        throw new ConversaoException(
                            $"a planilha é grande demais para a versão light (mais de {Numeros.Milhares(Excel.CelulasMaximas)} células).");
                    linhas.Add(valores);
                }
                Aparar(linhas);
                if (linhas.Count == 0)
                    sb.Append("*(planilha vazia)*\n\n");
                else
                    Md.Tabela(sb, linhas);
                if (cortou)
                    sb.Append($"*(colunas depois da {Excel.ColunasMaximas}ª foram omitidas)*\n\n");
                Md.VerificarTamanho(sb);
            }
            while (leitor.NextResult());
            return sb.ToString();
        }
    }

    private static bool ComecaComZip(string caminho)
    {
        using var arquivo = File.OpenRead(caminho);
        Span<byte> inicio = stackalloc byte[2];
        return arquivo.ReadAtLeast(inicio, 2, throwOnEndOfStream: false) == 2 && inicio.SequenceEqual(AssinaturaZip);
    }

    /// <summary>Mesmos formatos do conversor de .xlsx: datas yyyy-MM-dd, números sem casas inventadas.</summary>
    internal static string Valor(object? valor) => valor switch
    {
        null or DBNull => "",
        DateTime d when d.Year < 1900 => d.ToString("HH:mm:ss", CultureInfo.InvariantCulture),
        DateTime d when d.TimeOfDay == TimeSpan.Zero => d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        DateTime d => d.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
        TimeSpan t => t.ToString(@"hh\:mm\:ss", CultureInfo.InvariantCulture),
        double n => n.ToString("G15", CultureInfo.InvariantCulture),
        bool b => b ? "TRUE" : "FALSE",
        IFormattable f => f.ToString(null, CultureInfo.InvariantCulture),
        _ => valor.ToString() ?? "",
    };

    /// <summary>Tira linhas vazias do fim e colunas vazias da direita (o .xls costuma declarar a área formatada).</summary>
    private static void Aparar(List<IReadOnlyList<string>> linhas)
    {
        while (linhas.Count > 0 && linhas[^1].All(string.IsNullOrEmpty))
            linhas.RemoveAt(linhas.Count - 1);
        if (linhas.Count == 0)
            return;
        var usadas = linhas.Max(l =>
        {
            var n = l.Count;
            while (n > 0 && string.IsNullOrEmpty(l[n - 1]))
                n--;
            return n;
        });
        for (var i = 0; i < linhas.Count; i++)
        {
            if (linhas[i].Count > usadas)
                linhas[i] = linhas[i].Take(usadas).ToArray();
        }
    }
}
