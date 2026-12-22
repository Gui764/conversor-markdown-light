using System.Globalization;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using UglyToad.PdfPig;
using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;
using UglyToad.PdfPig.Exceptions;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using S = DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace ConversorRapido.Core;

/// <summary>Word (.docx): títulos, listas, negrito/itálico, links e tabelas.</summary>
internal static class Word
{
    private const int NivelMaximoDeTitulo = 6;
    private static readonly string[] EsquemasDeLinkSeguros = ["http", "https", "mailto", "ftp"];

    private sealed record Trecho(string Texto, bool Negrito, bool Italico, string? Link);

    private sealed class Contexto
    {
        private readonly MainDocumentPart _parte;
        private readonly Dictionary<string, string> _estilos;
        private readonly Dictionary<(int, int), bool> _marcadores = new();

        public bool EmLista { get; set; }
        public CancellationToken Ct { get; }

        public Contexto(MainDocumentPart parte, CancellationToken ct)
        {
            _parte = parte;
            Ct = ct;
            _estilos = (parte.StyleDefinitionsPart?.Styles?.Elements<W.Style>() ?? [])
                .Where(s => s.StyleId?.Value is not null)
                .GroupBy(s => s.StyleId!.Value!, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    g => g.Key,
                    g => g.First().StyleName?.Val?.Value?.ToLowerInvariant() ?? "",
                    StringComparer.OrdinalIgnoreCase);
        }

        public string NomeDoEstilo(string? id) =>
            id is not null && _estilos.TryGetValue(id, out var nome) ? nome : "";

        /// <summary>URL do link, só para esquemas seguros (nada de javascript: ou file:).</summary>
        public string? Link(string id)
        {
            var uri = _parte.HyperlinkRelationships.FirstOrDefault(r => r.Id == id)?.Uri;
            return uri is { IsAbsoluteUri: true } && EsquemasDeLinkSeguros.Contains(uri.Scheme) ? uri.ToString() : null;
        }

        public bool EhMarcador(int numId, int nivel)
        {
            if (_marcadores.TryGetValue((numId, nivel), out var sim))
                return sim;
            var numeracao = _parte.NumberingDefinitionsPart?.Numbering;
            var instancia = numeracao?.Elements<W.NumberingInstance>()
                .FirstOrDefault(n => n.NumberID?.Value == numId);
            var abstrato = instancia?.AbstractNumId?.Val?.Value;
            var nivelDef = numeracao?.Elements<W.AbstractNum>()
                .FirstOrDefault(a => a.AbstractNumberId?.Value == abstrato)?
                .Elements<W.Level>().FirstOrDefault(l => l.LevelIndex?.Value == nivel);
            var formato = nivelDef?.NumberingFormat?.Val;
            sim = formato is null || formato.Value.Equals(W.NumberFormatValues.Bullet);
            _marcadores[(numId, nivel)] = sim;
            return sim;
        }
    }

    public static string Converter(string caminho, CancellationToken ct)
    {
        Pacote.Validar(caminho, ct);
        using var doc = WordprocessingDocument.Open(caminho, false);
        var principal = doc.MainDocumentPart;
        var corpo = principal?.Document?.Body;
        if (principal is null || corpo is null)
            return "";

        var ctx = new Contexto(principal, ct);
        var sb = new StringBuilder();
        Blocos(sb, corpo, ctx);
        return sb.ToString();
    }

    private static void Blocos(StringBuilder sb, OpenXmlElement pai, Contexto ctx)
    {
        foreach (var el in pai.ChildElements)
        {
            ctx.Ct.ThrowIfCancellationRequested();
            switch (el)
            {
                case W.Paragraph p:
                    Paragrafo(sb, p, ctx);
                    break;
                case W.Table t:
                    FecharLista(sb, ctx);
                    Tabela(sb, t, ctx);
                    break;
                case W.SdtBlock sdt when sdt.SdtContentBlock is not null:
                    Blocos(sb, sdt.SdtContentBlock, ctx);
                    break;
            }
            Md.VerificarTamanho(sb);
        }
    }

    private static void FecharLista(StringBuilder sb, Contexto ctx)
    {
        if (!ctx.EmLista)
            return;
        sb.Append('\n');
        ctx.EmLista = false;
    }

    private static void Paragrafo(StringBuilder sb, W.Paragraph p, Contexto ctx)
    {
        var propriedades = p.ParagraphProperties;
        var estilo = ctx.NomeDoEstilo(propriedades?.ParagraphStyleId?.Val?.Value);
        var nivel = NivelDeTitulo(estilo);
        if (nivel > 0)
        {
            var titulo = Inline(p, ctx, formatar: false).Replace('\n', ' ').Trim();
            if (titulo.Length == 0)
                return;
            FecharLista(sb, ctx);
            sb.Append('#', nivel).Append(' ').Append(titulo).Append("\n\n");
            return;
        }

        var texto = Inline(p, ctx, formatar: true).Trim();
        if (texto.Length == 0)
            return;

        var numeracao = propriedades?.NumberingProperties;
        var numId = numeracao?.NumberingId?.Val?.Value ?? 0;
        if (numId != 0 || estilo.StartsWith("list bullet", StringComparison.Ordinal))
        {
            var nivelDaLista = numeracao?.NumberingLevelReference?.Val?.Value ?? 0;
            var marcador = numId == 0 || ctx.EhMarcador(numId, nivelDaLista) ? "- " : "1. ";
            sb.Append(' ', 2 * Math.Clamp(nivelDaLista, 0, 8)).Append(marcador)
              .Append(texto.Replace("\n", " ")).Append('\n');
            ctx.EmLista = true;
            return;
        }

        FecharLista(sb, ctx);
        sb.Append(texto).Append("\n\n");
    }

    /// <summary>"title" vira #; "heading N" vira N cerquilhas (os nomes internos não mudam com o idioma).</summary>
    internal static int NivelDeTitulo(string estilo)
    {
        if (estilo == "title")
            return 1;
        const string prefixo = "heading ";
        return estilo.StartsWith(prefixo, StringComparison.Ordinal)
               && int.TryParse(estilo.AsSpan(prefixo.Length), out var n)
               && n is >= 1 and <= NivelMaximoDeTitulo
            ? n
            : 0;
    }

    private static string Inline(OpenXmlElement pai, Contexto ctx, bool formatar)
    {
        var trechos = new List<Trecho>();
        Coletar(pai, trechos, null, ctx);

        var sb = new StringBuilder();
        var i = 0;
        while (i < trechos.Count)
        {
            // Junta trechos vizinhos com a mesma formatação para não gerar "**a****b**".
            var atual = trechos[i];
            var junto = new StringBuilder(atual.Texto);
            var j = i + 1;
            while (j < trechos.Count && trechos[j] with { Texto = atual.Texto } == atual)
                junto.Append(trechos[j++].Texto);
            i = j;

            var texto = Md.Escapar(junto.ToString());
            if (formatar)
                texto = Formatar(texto, atual.Negrito, atual.Italico);
            if (formatar && atual.Link is not null && texto.Trim().Length > 0)
                texto = $"[{texto}]({atual.Link.Replace(" ", "%20").Replace("(", "%28").Replace(")", "%29")})";
            sb.Append(texto);
        }
        return sb.ToString();
    }

    private static string Formatar(string texto, bool negrito, bool italico)
    {
        if (!negrito && !italico)
            return texto;
        var miolo = texto.Trim();
        if (miolo.Length == 0)
            return texto;
        var marca = negrito && italico ? "***" : negrito ? "**" : "*";
        var inicio = texto.IndexOf(miolo, StringComparison.Ordinal);
        return texto[..inicio] + marca + miolo + marca + texto[(inicio + miolo.Length)..];
    }

    private static void Coletar(OpenXmlElement pai, List<Trecho> trechos, string? link, Contexto ctx)
    {
        foreach (var filho in pai.ChildElements)
        {
            switch (filho)
            {
                case W.Run r:
                    var texto = TextoDoRun(r);
                    if (texto.Length > 0)
                    {
                        var props = r.RunProperties;
                        trechos.Add(new Trecho(texto, Ligado(props?.Bold), Ligado(props?.Italic), link));
                    }
                    break;
                case W.Hyperlink h:
                    var url = h.Id?.Value is string id ? ctx.Link(id) : null;
                    Coletar(h, trechos, url ?? link, ctx);
                    break;
                case W.DeletedRun or W.ParagraphProperties or W.RunProperties:
                    break;
                default:
                    if (filho.HasChildren)
                        Coletar(filho, trechos, link, ctx);
                    break;
            }
        }
    }

    private static bool Ligado(W.OnOffType? valor) => valor is not null && (valor.Val is null || valor.Val.Value);

    private static string TextoDoRun(W.Run r)
    {
        var sb = new StringBuilder();
        foreach (var c in r.ChildElements)
        {
            switch (c)
            {
                case W.Text t:
                    sb.Append(t.Text);
                    break;
                case W.TabChar:
                    sb.Append(' ');
                    break;
                case W.Break or W.CarriageReturn:
                    sb.Append('\n');
                    break;
                case W.NoBreakHyphen:
                    sb.Append('-');
                    break;
            }
        }
        return sb.ToString();
    }

    private static void Tabela(StringBuilder sb, W.Table t, Contexto ctx)
    {
        // Descendants (e não Elements): o texto de tabelas dentro da célula entra achatado na própria
        // célula, em vez de sumir. O Markdown não tem tabela dentro de tabela.
        var linhas = t.Elements<W.TableRow>()
            .Select(tr => (IReadOnlyList<string>)tr.Elements<W.TableCell>()
                .Select(c => string.Join(" ", c.Descendants<W.Paragraph>()
                    .Select(p => Inline(p, ctx, formatar: true).Trim())
                    .Where(s => s.Length > 0)))
                .ToList())
            .ToList();
        Md.Tabela(sb, linhas);
    }
}

/// <summary>Excel (.xlsx): uma seção por planilha, com tabela; datas em yyyy-MM-dd.</summary>
internal static class Excel
{
    public const int ColunasMaximas = 1024;
    public const int CelulasMaximas = 5_000_000;
    private const int LimiteDeColunasDoExcel = 16_384;
    private const double DiasEntre1900e1904 = 1462;
    private const double MenorDataOle = -657435.0;
    private const double MaiorDataOle = 2958465.99999999;
    private static readonly HashSet<uint> FormatosDeDataEmbutidos = [14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47];
    private static readonly Regex PartesSemData = new(@"""[^""]*""|\[[^\]]*\]|\\.", RegexOptions.NonBacktracking);

    private sealed record Leitura(string[] Compartilhadas, bool[] EstiloEhData, bool Data1904, CancellationToken Ct)
    {
        public int Celulas { get; set; }
    }

    public static string Converter(string caminho, CancellationToken ct)
    {
        Pacote.Validar(caminho, ct);
        using var doc = SpreadsheetDocument.Open(caminho, false);
        var livro = doc.WorkbookPart;
        var planilhas = livro?.Workbook?.Sheets?.Elements<S.Sheet>();
        if (livro is null || planilhas is null)
            return "";

        var leitura = new Leitura(
            StringsCompartilhadas(livro.SharedStringTablePart, ct),
            EstilosDeData(livro),
            livro.Workbook?.WorkbookProperties?.Date1904?.Value == true,
            ct);

        var sb = new StringBuilder();
        foreach (var planilha in planilhas)
        {
            if (planilha.Id?.Value is not string id || livro.GetPartById(id) is not WorksheetPart parte)
                continue;
            sb.Append("## ").Append(Md.Escapar(planilha.Name?.Value ?? "Planilha")).Append("\n\n");
            var (linhas, cortou) = LerLinhas(parte, leitura);
            if (linhas.Count == 0)
                sb.Append("*(planilha vazia)*\n\n");
            else
                Md.Tabela(sb, linhas);
            if (cortou)
                sb.Append($"*(colunas depois da {ColunasMaximas}ª foram omitidas)*\n\n");
        }
        return sb.ToString();
    }

    /// <summary>Lê as strings compartilhadas em fluxo, item a item, sem montar a árvore inteira.</summary>
    private static string[] StringsCompartilhadas(SharedStringTablePart? parte, CancellationToken ct)
    {
        if (parte is null)
            return [];
        var lista = new List<string>();
        using var leitor = OpenXmlReader.Create(parte);
        if (!leitor.Read())
            return [];
        while (!leitor.EOF)
        {
            if (leitor.ElementType == typeof(S.SharedStringItem) && leitor.IsStartElement)
            {
                if (lista.Count % 65_536 == 0)
                    ct.ThrowIfCancellationRequested();
                if (leitor.LoadCurrentElement() is S.SharedStringItem item)
                    lista.Add(TextoDoItem(item));
            }
            else if (!leitor.Read())
                break;
        }
        return lista.ToArray();
    }

    private static string TextoDoItem(S.SharedStringItem item) =>
        string.Concat(item.Elements<S.Text>().Select(t => t.Text))
        + string.Concat(item.Elements<S.Run>().Select(r => r.Text?.Text));

    private static bool[] EstilosDeData(WorkbookPart livro)
    {
        var folha = livro.WorkbookStylesPart?.Stylesheet;
        if (folha is null)
            return [];
        var personalizados = (folha.NumberingFormats?.Elements<S.NumberingFormat>() ?? [])
            .Where(n => n.NumberFormatId?.Value is not null)
            .GroupBy(n => n.NumberFormatId!.Value)
            .ToDictionary(g => g.Key, g => g.First().FormatCode?.Value ?? "");
        return (folha.CellFormats?.Elements<S.CellFormat>() ?? [])
            .Select(cf =>
            {
                var id = cf.NumberFormatId?.Value ?? 0;
                return FormatosDeDataEmbutidos.Contains(id)
                       || (personalizados.TryGetValue(id, out var codigo) && PareceData(codigo));
            })
            .ToArray();
    }

    internal static bool PareceData(string codigo)
    {
        var limpo = PartesSemData.Replace(codigo, "").ToLowerInvariant();
        return limpo != "general" && limpo.IndexOfAny(['d', 'y', 'h', 's']) >= 0;
    }

    private static (List<IReadOnlyList<string>> Linhas, bool Cortou) LerLinhas(WorksheetPart parte, Leitura leitura)
    {
        var linhas = new List<IReadOnlyList<string>>();
        var cortou = false;
        using var leitor = OpenXmlReader.Create(parte);
        if (!leitor.Read())
            return (linhas, cortou);
        while (!leitor.EOF)
        {
            if (leitor.ElementType != typeof(S.Row) || !leitor.IsStartElement)
            {
                if (!leitor.Read())
                    break;
                continue;
            }
            leitura.Ct.ThrowIfCancellationRequested();
            // LoadCurrentElement já avança o leitor para o próximo elemento.
            if (leitor.LoadCurrentElement() is not S.Row linha)
                continue;

            // Células podem vir fora de ordem ou com buracos: posiciona cada uma pela referência.
            var porColuna = new SortedDictionary<int, string>();
            var proxima = 0;
            foreach (var celula in linha.Elements<S.Cell>())
            {
                var coluna = celula.CellReference?.Value is string referencia ? IndiceDaColuna(referencia) : proxima;
                proxima = coluna + 1;
                if (coluna >= ColunasMaximas)
                {
                    cortou = true;
                    continue;
                }
                var valor = Valor(celula, leitura);
                if (valor.Length > 0)
                    porColuna[coluna] = valor;
            }
            if (porColuna.Count == 0)
                continue;

            var largura = porColuna.Keys.Max() + 1;
            leitura.Celulas += largura;
            if (leitura.Celulas > CelulasMaximas)
                throw new ConversaoException(
                    $"a planilha é grande demais para a versão light (mais de {Numeros.Milhares(CelulasMaximas)} células).");
            var valores = new string[largura];
            Array.Fill(valores, "");
            foreach (var (coluna, valor) in porColuna)
                valores[coluna] = valor;
            linhas.Add(valores);
        }
        return (linhas, cortou);
    }

    /// <summary>"A1" → 0, "Z9" → 25, "AA3" → 26; referências absurdas param na última coluna do Excel.</summary>
    internal static int IndiceDaColuna(string referencia)
    {
        var indice = 0;
        foreach (var c in referencia)
        {
            if (!char.IsAsciiLetter(c))
                break;
            indice = indice * 26 + (char.ToUpperInvariant(c) - 'A' + 1);
            if (indice > LimiteDeColunasDoExcel)
                break;
        }
        return Math.Max(0, Math.Min(indice, LimiteDeColunasDoExcel) - 1);
    }

    private static string Valor(S.Cell celula, Leitura leitura)
    {
        var bruto = celula.CellValue?.Text;
        var tipo = celula.DataType?.Value;

        if (tipo == S.CellValues.SharedString)
            return int.TryParse(bruto, out var i) && i >= 0 && i < leitura.Compartilhadas.Length
                ? leitura.Compartilhadas[i]
                : "";
        if (tipo == S.CellValues.InlineString)
            return celula.InlineString?.InnerText ?? "";
        if (tipo == S.CellValues.Boolean)
            return bruto == "1" ? "TRUE" : "FALSE";
        if (tipo is not null && tipo != S.CellValues.Number)
            return bruto ?? "";
        if (!double.TryParse(bruto, NumberStyles.Float, CultureInfo.InvariantCulture, out var numero))
            return bruto ?? "";

        var estilo = celula.StyleIndex?.Value ?? 0;
        if (estilo < leitura.EstiloEhData.Length && leitura.EstiloEhData[estilo])
        {
            if (numero is >= 0 and < 1)
                return DateTime.FromOADate(numero).ToString("HH:mm:ss", CultureInfo.InvariantCulture);
            // Planilhas antigas do Mac contam os dias a partir de 1904.
            var dias = leitura.Data1904 ? numero + DiasEntre1900e1904 : numero;
            if (dias is >= MenorDataOle and <= MaiorDataOle)
            {
                var data = DateTime.FromOADate(dias);
                return data.TimeOfDay == TimeSpan.Zero
                    ? data.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                    : data.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            }
        }
        return numero.ToString("G15", CultureInfo.InvariantCulture);
    }
}

/// <summary>PowerPoint (.pptx): um bloco por slide, com título, textos, tabelas e notas.</summary>
internal static class PowerPoint
{
    public static string Converter(string caminho, CancellationToken ct)
    {
        Pacote.Validar(caminho, ct);
        using var doc = PresentationDocument.Open(caminho, false);
        var apresentacao = doc.PresentationPart;
        var slides = apresentacao?.Presentation?.SlideIdList?.Elements<P.SlideId>();
        if (apresentacao is null || slides is null)
            return "";

        var sb = new StringBuilder();
        var numero = 0;
        foreach (var slide in slides)
        {
            ct.ThrowIfCancellationRequested();
            numero++;
            if (slide.RelationshipId?.Value is not string rel || apresentacao.GetPartById(rel) is not SlidePart parte)
                continue;
            sb.Append("<!-- Slide ").Append(numero).Append(" -->\n");
            if (parte.Slide?.CommonSlideData?.ShapeTree is { } arvore)
                Formas(sb, arvore);

            var notas = (parte.NotesSlidePart?.NotesSlide?.CommonSlideData?.ShapeTree?.Elements<P.Shape>() ?? [])
                .Where(s => Placeholder(s) == P.PlaceholderValues.Body)
                .Select(TextoDaForma)
                .Where(t => t.Length > 0)
                .ToList();
            if (notas.Count > 0)
                sb.Append("### Notas:\n").AppendJoin("\n", notas).Append("\n\n");
            Md.VerificarTamanho(sb);
        }
        return sb.ToString();
    }

    private static void Formas(StringBuilder sb, OpenXmlElement arvore)
    {
        foreach (var el in arvore.ChildElements)
        {
            switch (el)
            {
                case P.Shape forma:
                    var texto = TextoDaForma(forma);
                    if (texto.Length == 0)
                        break;
                    var tipo = Placeholder(forma);
                    if (tipo == P.PlaceholderValues.Title || tipo == P.PlaceholderValues.CenteredTitle)
                        sb.Append("# ").Append(texto.Replace('\n', ' ')).Append("\n\n");
                    else
                        sb.Append(texto).Append("\n\n");
                    break;
                case P.GraphicFrame quadro when quadro.Descendants<A.Table>().FirstOrDefault() is { } tabela:
                    var linhas = tabela.Elements<A.TableRow>()
                        .Select(r => (IReadOnlyList<string>)r.Elements<A.TableCell>()
                            .Select(c => string.Join(" ", c.Descendants<A.Paragraph>().Select(TextoDoParagrafo)
                                .Where(t => t.Length > 0)))
                            .ToList())
                        .ToList();
                    Md.Tabela(sb, linhas);
                    break;
                case P.Picture imagem:
                    var descricao = imagem.NonVisualPictureProperties?.NonVisualDrawingProperties?.Description?.Value;
                    if (!string.IsNullOrWhiteSpace(descricao))
                        sb.Append("*[imagem: ").Append(Md.Escapar(descricao.Replace('\n', ' ').Trim())).Append("]*\n\n");
                    break;
                case P.GroupShape grupo:
                    // A profundidade de grupos já foi limitada por Pacote.Validar.
                    Formas(sb, grupo);
                    break;
            }
        }
    }

    private static P.PlaceholderValues? Placeholder(P.Shape forma)
    {
        var ph = forma.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape;
        if (ph is null)
            return null;
        // Placeholder sem tipo explícito é, pela especificação, do tipo "body".
        return ph.Type?.Value ?? P.PlaceholderValues.Body;
    }

    private static string TextoDaForma(P.Shape forma) =>
        forma.TextBody is null
            ? ""
            : string.Join("\n", forma.TextBody.Elements<A.Paragraph>().Select(TextoDoParagrafo).Where(t => t.Length > 0));

    private static string TextoDoParagrafo(A.Paragraph p) =>
        Md.Escapar(string.Concat(p.Descendants<A.Text>().Select(t => t.Text)).Trim());
}

/// <summary>
/// PDF: texto de cada página na ordem de leitura. Páginas sem texto selecionável (digitalizadas ou fotos)
/// são desenhadas como imagem e passam pelo OCR do Windows.
/// </summary>
internal static class Pdf
{
    public static async Task<string> ConverterAsync(string caminho, CancellationToken ct)
    {
        var paginas = LerTexto(caminho, ct);
        var semTexto = Enumerable.Range(0, paginas.Count).Where(i => PareceSemTexto(paginas[i])).ToList();
        if (semTexto.Count == 0)
            return Juntar(paginas, comTitulos: false);

        Dictionary<int, string> lidas;
        try
        {
            lidas = await Ocr.PaginasDePdfAsync(caminho, semTexto, ct).ConfigureAwait(false);
        }
        catch (ConversaoException) when (paginas.Any(p => p is not null))
        {
            return Juntar(paginas, comTitulos: false); // sem OCR (ex.: nenhum idioma instalado): fica o texto que havia
        }
        // O OCR só substitui o texto da página quando achou algo; senão fica o pouco que havia (ex.: "Fim").
        foreach (var (i, texto) in lidas)
            if (!string.IsNullOrWhiteSpace(texto))
                paginas[i] = texto;
        if (paginas.All(p => p is null))
            throw new ConversaoException("o PDF não tem texto selecionável e o OCR não encontrou texto nas páginas.");

        // Com OCR, cada página ganha um título: assim dá para achar no .md o que veio de qual folha.
        return Juntar(paginas, comTitulos: true);
    }

    /// <summary>Texto de cada página, ou <c>null</c> quando a página não tem texto selecionável.</summary>
    private static List<string?> LerTexto(string caminho, CancellationToken ct)
    {
        try
        {
            using var pdf = PdfDocument.Open(caminho);
            var paginas = new List<string?>();
            long total = 0;
            foreach (var pagina in pdf.GetPages())
            {
                ct.ThrowIfCancellationRequested();
                var texto = ContentOrderTextExtractor.GetText(pagina);
                paginas.Add(string.IsNullOrWhiteSpace(texto) ? null : texto.Trim());
                total += texto?.Length ?? 0;
                if (total > Conversor.LimiteSaida)
                    throw Md.SaidaGrandeDemais();
            }
            return paginas;
        }
        catch (PdfDocumentEncryptedException e)
        {
            throw new ConversaoException("o PDF está protegido por senha.", e);
        }
    }

    /// <summary>Menos letras/dígitos que isso: folha escaneada com só um número de página ou carimbo.</summary>
    internal const int MinimoDeCaracteres = 10;

    /// <summary>
    /// Uma folha escaneada às vezes traz um número de página ou carimbo selecionável; isso não conta
    /// como texto da página, que então passa pelo OCR.
    /// </summary>
    internal static bool PareceSemTexto(string? texto) =>
        texto is null || texto.Count(char.IsLetterOrDigit) < MinimoDeCaracteres;

    private static string Juntar(List<string?> paginas, bool comTitulos)
    {
        var sb = new StringBuilder();
        for (var i = 0; i < paginas.Count; i++)
        {
            if (comTitulos)
                sb.Append("## Página ").Append(i + 1).Append("\n\n")
                  .Append(paginas[i] ?? "*(nenhum texto encontrado nesta página)*").Append("\n\n");
            else if (paginas[i] is { } texto)
                sb.Append(texto).Append("\n\n");
            Md.VerificarTamanho(sb);
        }
        return sb.ToString();
    }
}

/// <summary>HTML: remove scripts e estilos e converte o resto com ReverseMarkdown.</summary>
internal static partial class Html
{
    /// <summary>Aninhamento máximo de tags: acima disso o conversor fica quadrático ou estoura a pilha.</summary>
    public const int ProfundidadeMaxima = 2000;

    // Uma regex por tag, cada uma com o próprio fechamento ("<script>x</style>y</script>" some inteiro).
    // NonBacktracking: tempo linear garantido, mesmo com milhares de tags sem fechar.
    // Sem fechamento, o conteúdo vai até o fim do arquivo, como no navegador.
    private static readonly Regex[] SemConteudo = new[] { "script", "style", "noscript", "template" }
        .Select(t => new Regex($@"<{t}(\s[^>]*)?>.*?(</{t}\s*>|$)",
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.NonBacktracking))
        .Append(new Regex("<!--.*?(-->|$)", RegexOptions.Singleline | RegexOptions.NonBacktracking))
        .ToArray();

    // href="javascript:…" (e vbscript:/data:) vira link sem destino: o .md não deve carregar código clicável.
    private static readonly Regex[] HrefPerigoso =
    [
        new(@"\shref\s*=\s*""\s*(javascript|vbscript|data):[^""]*""", RegexOptions.IgnoreCase | RegexOptions.NonBacktracking),
        new(@"\shref\s*=\s*'\s*(javascript|vbscript|data):[^']*'", RegexOptions.IgnoreCase | RegexOptions.NonBacktracking),
        new(@"\shref\s*=\s*(javascript|vbscript|data):[^\s>]*", RegexOptions.IgnoreCase | RegexOptions.NonBacktracking),
    ];

    private static readonly Regex Tag = new(@"<(/?)([a-zA-Z][a-zA-Z0-9-]*)[^>]*>", RegexOptions.NonBacktracking);

    // Elementos sem fechamento obrigatório não contam como aninhamento.
    private static readonly HashSet<string> SemFechamento = new(StringComparer.OrdinalIgnoreCase)
    {
        "area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "source", "track", "wbr",
        "p", "li", "dt", "dd", "td", "th", "tr", "option", "!doctype",
    };

    public static string Converter(string caminho, CancellationToken ct) => ConverterTexto(Arquivos.LerTexto(caminho), ct);

    /// <summary>Converte HTML já lido (capítulo de EPUB, corpo de e-mail), com as mesmas proteções.</summary>
    public static string ConverterTexto(string html, CancellationToken ct)
    {
        foreach (var regex in SemConteudo.Concat(HrefPerigoso))
        {
            ct.ThrowIfCancellationRequested();
            html = regex.Replace(html, "");
        }
        if (Profundidade(html) > ProfundidadeMaxima)
            throw new ConversaoException("a estrutura do HTML é profunda demais para converter com segurança.");

        var config = new ReverseMarkdown.Config { GithubFlavored = true };
        config.Tags.Unknown = ReverseMarkdown.Config.UnknownTagsOption.Bypass;
        config.Formatting.RemoveComments = true;
        config.Links.SmartHref = true;
        return new ReverseMarkdown.Converter(config).Convert(html);
    }

    /// <summary>Maior aninhamento de tags abertas (aproximado, tolerante a HTML malformado).</summary>
    internal static int Profundidade(string html)
    {
        int atual = 0, maior = 0;
        foreach (Match m in Tag.Matches(html))
        {
            var nome = m.Groups[2].Value;
            if (SemFechamento.Contains(nome) || m.Value.EndsWith("/>", StringComparison.Ordinal))
                continue;
            if (m.Groups[1].Length > 0)
                atual = Math.Max(0, atual - 1);
            else
                maior = Math.Max(maior, ++atual);
        }
        return maior;
    }
}

/// <summary>CSV: detecta ; , ou tab e monta uma tabela.</summary>
internal static class Csv
{
    private const int ChecarCancelamentoACada = 1 << 16;

    public static string Converter(string caminho, CancellationToken ct)
    {
        var texto = Arquivos.LerTexto(caminho);
        var linhas = Ler(texto, DetectarSeparador(texto), ct);
        var sb = new StringBuilder();
        Md.Tabela(sb, linhas);
        return sb.ToString();
    }

    internal static char DetectarSeparador(string texto)
    {
        int virgulas = 0, pontoEVirgulas = 0, tabs = 0;
        var aspas = false;
        foreach (var c in texto)
        {
            if (c == '"')
                aspas = !aspas;
            else if (!aspas && c == '\n')
                break;
            else if (!aspas)
            {
                if (c == ',') virgulas++;
                else if (c == ';') pontoEVirgulas++;
                else if (c == '\t') tabs++;
            }
        }
        if (pontoEVirgulas >= virgulas && pontoEVirgulas >= tabs && pontoEVirgulas > 0)
            return ';';
        return tabs > virgulas ? '\t' : ',';
    }

    /// <summary>Leitura RFC 4180: aspas duplas escapam separadores, quebras e aspas ("").</summary>
    internal static List<IReadOnlyList<string>> Ler(string texto, char separador, CancellationToken ct = default)
    {
        var linhas = new List<IReadOnlyList<string>>();
        var linha = new List<string>();
        var campo = new StringBuilder();
        var aspas = false;

        void FecharCampo()
        {
            linha.Add(campo.ToString());
            campo.Clear();
        }

        void FecharLinha()
        {
            FecharCampo();
            if (linha.Count > 1 || linha[0].Length > 0)
                linhas.Add(linha);
            linha = new List<string>();
        }

        for (var i = 0; i < texto.Length; i++)
        {
            if (i % ChecarCancelamentoACada == 0)
                ct.ThrowIfCancellationRequested();
            var c = texto[i];
            if (aspas)
            {
                if (c != '"')
                    campo.Append(c);
                else if (i + 1 < texto.Length && texto[i + 1] == '"')
                {
                    campo.Append('"');
                    i++;
                }
                else
                    aspas = false;
            }
            else if (c == '"')
                aspas = true;
            else if (c == separador)
                FecharCampo();
            else if (c == '\n')
                FecharLinha();
            else if (c != '\r')
                campo.Append(c);
        }
        if (campo.Length > 0 || linha.Count > 0)
            FecharLinha();
        return linhas;
    }
}

/// <summary>Texto puro, JSON e XML.</summary>
internal static class Texto
{
    private static readonly JsonWriterOptions JsonBonito = new()
    {
        Indented = true,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping, // só para exibir no .md, nunca em HTML
    };

    public static string Converter(string caminho, CancellationToken ct) => Arquivos.LerTexto(caminho);

    /// <summary>Arquivo sem conteúdo devolve "" (vira o erro "não há texto"), não um bloco de código vazio.</summary>
    public static string ConverterCodigo(string caminho, string linguagem)
    {
        var texto = Arquivos.LerTexto(caminho);
        return string.IsNullOrWhiteSpace(texto) ? "" : Md.BlocoDeCodigo(texto, linguagem);
    }

    public static string ConverterJson(string caminho, CancellationToken ct)
    {
        var texto = Arquivos.LerTexto(caminho);
        if (string.IsNullOrWhiteSpace(texto))
            return "";
        try
        {
            // MaxDepth padrão (64) recusa aninhamentos absurdos; aí o JSON aparece como está.
            using var doc = JsonDocument.Parse(texto, new JsonDocumentOptions
            {
                AllowTrailingCommas = true,
                CommentHandling = JsonCommentHandling.Skip,
            });
            // Utf8JsonWriter em vez de JsonSerializer: não usa reflexão e funciona no .exe com trimming.
            using var memoria = new MemoryStream();
            using (var escritor = new Utf8JsonWriter(memoria, JsonBonito))
                doc.RootElement.WriteTo(escritor);
            texto = Encoding.UTF8.GetString(memoria.ToArray());
        }
        catch (JsonException)
        {
            // JSON inválido: mostra como está, dentro do bloco de código.
        }
        return Md.BlocoDeCodigo(texto, "json");
    }
}
