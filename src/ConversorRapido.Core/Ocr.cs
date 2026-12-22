using Windows.Graphics.Imaging;
using Windows.Media.Ocr;
using Windows.Storage;
using Windows.Storage.Streams;
using WinPdf = Windows.Data.Pdf;

namespace ConversorRapido.Core;

/// <summary>Imagens e PDFs digitalizados: OCR do próprio Windows, no idioma do usuário. Nada sai do computador.</summary>
internal static class Ocr
{
    /// <summary>Acima disso a imagem nem é decodificada (proteção contra "bombas" de pixels).</summary>
    public const ulong PixelsMaximos = 250_000_000;

    /// <summary>Lado máximo enviado ao OCR: ~100 MB de memória por imagem no pior caso.</summary>
    private const uint LadoMaximo = 5000;

    /// <summary>Resolução usada para desenhar uma página de PDF antes do OCR.</summary>
    private const double DpiDaPagina = 300;

    /// <summary>Unidade de <c>PdfPage.Size</c>: DIPs, 96 por polegada.</summary>
    private const double DipsPorPolegada = 96;

    private static uint Lado => Math.Min(LadoMaximo, OcrEngine.MaxImageDimension);

    private static OcrEngine CriarMotor() =>
        OcrEngine.TryCreateFromUserProfileLanguages()
        ?? throw new ConversaoException("o Windows não tem nenhum idioma com OCR instalado.");

    private static async Task<List<string>> ReconhecerAsync(OcrEngine motor, SoftwareBitmap imagem, CancellationToken ct)
    {
        var resultado = await motor.RecognizeAsync(imagem).AsTask(ct).ConfigureAwait(false);
        var caixas = new List<Caixa>();
        foreach (var linha in resultado.Lines)
        {
            if (linha.Words.Count == 0 || string.IsNullOrWhiteSpace(linha.Text))
                continue;
            var r = linha.Words.Select(p => p.BoundingRect).ToList();
            caixas.Add(new Caixa(r.Min(p => p.X), r.Min(p => p.Y),
                r.Max(p => p.X + p.Width), r.Max(p => p.Y + p.Height), linha.Text));
        }
        // Escapa depois de juntar: "-2" no meio da linha de uma matriz não é marcador de lista.
        return JuntarNaMesmaAltura(caixas, imagem.PixelWidth).Select(Md.Escapar).ToList();
    }

    /// <summary>Uma linha reconhecida pelo OCR e o retângulo que ela ocupa na imagem, em pixels.</summary>
    internal readonly record struct Caixa(double X0, double Y0, double X1, double Y1, string Texto);

    /// <summary>Fração da altura que precisa coincidir para estar "na mesma altura".</summary>
    private const double SobreposicaoMinima = 0.5;

    /// <summary>Linha mais estreita que isso (fração da largura da imagem): título curto, pontuação, número.</summary>
    private const double FracaoEstreita = 0.3;

    /// <summary>Caixas mais altas que isso (× altura mediana), como colchetes de matriz, ficam sozinhas.</summary>
    private const double AlturaMaxima = 2.0;

    /// <summary>Traços e pontos pequenos não baixam a régua abaixo disso (× altura mediana).</summary>
    private const double AlturaMinima = 0.3;

    /// <summary>Linha com texto corrido: pelo menos isso de largura (× altura mediana).</summary>
    private const double LarguraDeTexto = 6.0;

    /// <summary>Quantos grupos acima ainda podem receber uma linha.</summary>
    private const int GruposRecentes = 8;

    /// <summary>
    /// O OCR do Windows devolve como linhas separadas o que está lado a lado na folha: o título da questão e a
    /// pontuação, os números de cada linha de uma matriz. Aqui elas viram uma linha só, da esquerda para a direita.
    /// Para não estragar outros documentos:
    /// <list type="bullet">
    /// <item>duas linhas largas nunca se juntam (são duas colunas de texto);</item>
    /// <item>uma linha alinhada à esquerda com uma linha de texto logo acima ou abaixo faz parte de uma coluna;
    /// se todos os pedaços da mesma altura são de colunas (o fim de um parágrafo e a linha da coluna vizinha,
    /// ou colunas estreitas de jornal), eles não se juntam. A pontuação e os números de uma matriz não ficam
    /// alinhados com texto, então juntam;</item>
    /// <item>a linha é comparada com a primeira do grupo, para não ir encadeando linhas cada vez mais baixas;</item>
    /// <item>caixas muito altas (um colchete de matriz) ou sem altura ficam sozinhas.</item>
    /// </list>
    /// </summary>
    internal static List<string> JuntarNaMesmaAltura(IEnumerable<Caixa> caixas, double largura)
    {
        var ordenadas = caixas.OrderBy(c => c.Y0).ThenBy(c => c.X0).ToList();
        if (ordenadas.Count == 0)
            return [];
        var alturas = ordenadas.Select(c => c.Y1 - c.Y0).Order().ToList();
        var mediana = Math.Max(alturas[alturas.Count / 2], 1);
        var estreito = FracaoEstreita * Math.Max(largura, 1);

        bool Larga(Caixa c) => c.X1 - c.X0 >= estreito;
        bool Sozinha(Caixa c) => c.Y1 - c.Y0 is var h && (h <= 0 || h > AlturaMaxima * mediana);

        var emColuna = new Dictionary<int, bool>();
        bool FazParteDeColuna(int i)
        {
            if (!emColuna.TryGetValue(i, out var sim))
            {
                var c = ordenadas[i];
                sim = ordenadas.Where((o, j) => j != i
                        && o.X1 - o.X0 >= LarguraDeTexto * mediana
                        && Math.Abs(o.X0 - c.X0) <= mediana
                        && Math.Max(o.Y0 - c.Y1, c.Y0 - o.Y1) <= 1.5 * mediana)
                    .Any();
                emColuna[i] = sim;
            }
            return sim;
        }

        bool PodeJuntar(int i, List<int> grupo)
        {
            if (Larga(ordenadas[i]) && grupo.Any(j => Larga(ordenadas[j])))
                return false;
            return !(FazParteDeColuna(i) && grupo.All(FazParteDeColuna));
        }

        var grupos = new List<List<int>>();
        for (var i = 0; i < ordenadas.Count; i++)
        {
            var c = ordenadas[i];
            List<int>? melhor = null;
            var melhorSobra = 0.0;
            if (!Sozinha(c))
            {
                var altura = c.Y1 - c.Y0;
                foreach (var grupo in grupos.Skip(Math.Max(0, grupos.Count - GruposRecentes)))
                {
                    var ancora = ordenadas[grupo[0]];
                    if (Sozinha(ancora))
                        continue;
                    var regua = SobreposicaoMinima * Math.Max(Math.Min(altura, ancora.Y1 - ancora.Y0), AlturaMinima * mediana);
                    var sobra = Math.Min(c.Y1, ancora.Y1) - Math.Max(c.Y0, ancora.Y0);
                    if (sobra >= regua && sobra > melhorSobra && PodeJuntar(i, grupo))
                        (melhor, melhorSobra) = (grupo, sobra);
                }
            }
            if (melhor is null)
                grupos.Add([i]);
            else
                melhor.Add(i);
        }
        return grupos
            .OrderBy(g => g.Min(j => ordenadas[j].Y0))
            .Select(g => string.Join(" ", g.Select(j => ordenadas[j]).OrderBy(c => c.X0).Select(c => c.Texto)))
            .ToList();
    }

    public static async Task<string> ConverterAsync(string caminho, CancellationToken ct)
    {
        var motor = CriarMotor();

        var arquivo = await StorageFile.GetFileFromPathAsync(Path.GetFullPath(caminho)).AsTask(ct).ConfigureAwait(false);
        using var fluxo = await arquivo.OpenReadAsync().AsTask(ct).ConfigureAwait(false);
        var decodificador = await BitmapDecoder.CreateAsync(fluxo).AsTask(ct).ConfigureAwait(false);

        // Com RespectExifOrientation, as dimensões de destino são as já giradas (Oriented*).
        var largura = decodificador.OrientedPixelWidth;
        var altura = decodificador.OrientedPixelHeight;
        if (largura == 0 || altura == 0)
            throw new ConversaoException("a imagem não tem pixels.");
        if ((ulong)largura * altura > PixelsMaximos)
            throw new ConversaoException($"a imagem é grande demais (mais de {PixelsMaximos / 1_000_000} megapixels).");

        var transformacao = new BitmapTransform();
        var lado = Lado;
        var maior = Math.Max(largura, altura);
        if (maior > lado)
        {
            var escala = (double)lado / maior;
            transformacao.ScaledWidth = (uint)Math.Max(1, largura * escala);
            transformacao.ScaledHeight = (uint)Math.Max(1, altura * escala);
            transformacao.InterpolationMode = BitmapInterpolationMode.Fant;
        }

        using var imagem = await decodificador.GetSoftwareBitmapAsync(
                BitmapPixelFormat.Bgra8,
                BitmapAlphaMode.Premultiplied,
                transformacao,
                ExifOrientationMode.RespectExifOrientation,
                ColorManagementMode.DoNotColorManage)
            .AsTask(ct).ConfigureAwait(false);
        var linhas = await ReconhecerAsync(motor, imagem, ct).ConfigureAwait(false);

        var titulo = $"# {Md.Escapar(Path.GetFileNameWithoutExtension(caminho))}\n\n";
        return linhas.Count == 0
            ? titulo + "*(nenhum texto encontrado na imagem)*\n"
            : titulo + string.Join("\n\n", linhas) + "\n"; // linha vazia: cada linha fica separada ao exibir
    }

    /// <summary>
    /// Desenha as páginas indicadas (índices a partir de 0) com o leitor de PDF do Windows e passa cada
    /// uma pelo OCR. Devolve o texto de cada página, uma linha reconhecida por parágrafo.
    /// </summary>
    public static async Task<Dictionary<int, string>> PaginasDePdfAsync(
        string caminho, IReadOnlyCollection<int> paginas, CancellationToken ct)
    {
        var motor = CriarMotor();
        var arquivo = await StorageFile.GetFileFromPathAsync(Path.GetFullPath(caminho)).AsTask(ct).ConfigureAwait(false);
        // Abrir pelo fluxo, e não por LoadFromFileAsync: o PdfDocument do Windows não tem Dispose e
        // seguraria o arquivo até o coletor de lixo passar, impedindo mover ou apagar o PDF.
        using var entrada = await arquivo.OpenReadAsync().AsTask(ct).ConfigureAwait(false);
        WinPdf.PdfDocument pdf;
        try
        {
            pdf = await WinPdf.PdfDocument.LoadFromStreamAsync(entrada).AsTask(ct).ConfigureAwait(false);
        }
        catch (Exception e) when (e is not OperationCanceledException)
        {
            throw new ConversaoException("o leitor de PDF do Windows não conseguiu abrir o arquivo para o OCR.", e);
        }

        var textos = new Dictionary<int, string>();
        long total = 0;
        foreach (var i in paginas)
        {
            ct.ThrowIfCancellationRequested();
            if (i < 0 || i >= pdf.PageCount)
                continue;
            using var pagina = pdf.GetPage((uint)i);
            using var fluxo = new InMemoryRandomAccessStream();
            await pagina.RenderToStreamAsync(fluxo, OpcoesDeDesenho(pagina.Size)).AsTask(ct).ConfigureAwait(false);
            var decodificador = await BitmapDecoder.CreateAsync(fluxo).AsTask(ct).ConfigureAwait(false);
            using var imagem = await decodificador.GetSoftwareBitmapAsync(
                    BitmapPixelFormat.Bgra8, BitmapAlphaMode.Premultiplied)
                .AsTask(ct).ConfigureAwait(false);
            textos[i] = string.Join("\n\n", await ReconhecerAsync(motor, imagem, ct).ConfigureAwait(false));
            total += textos[i].Length;
            if (total > Conversor.LimiteSaida)
                throw Md.SaidaGrandeDemais();
        }
        return textos;
    }

    /// <summary>~300 dpi, sem passar do lado máximo aceito pelo OCR e mantendo a proporção da página.</summary>
    internal static WinPdf.PdfPageRenderOptions OpcoesDeDesenho(Windows.Foundation.Size tamanho)
    {
        var largura = Math.Max(1, tamanho.Width);
        var altura = Math.Max(1, tamanho.Height);
        var escala = DpiDaPagina / DipsPorPolegada;
        var maior = Math.Max(largura, altura) * escala;
        if (maior > Lado)
            escala *= Lado / maior;
        return new WinPdf.PdfPageRenderOptions
        {
            DestinationWidth = (uint)Math.Max(1, Math.Round(largura * escala)),
            DestinationHeight = (uint)Math.Max(1, Math.Round(altura * escala)),
        };
    }
}
