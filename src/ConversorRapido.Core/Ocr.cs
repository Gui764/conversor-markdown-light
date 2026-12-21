using Windows.Graphics.Imaging;
using Windows.Media.Ocr;
using Windows.Storage;

namespace ConversorRapido.Core;

/// <summary>Imagens: OCR do próprio Windows, no idioma do usuário. Nada sai do computador.</summary>
internal static class Ocr
{
    /// <summary>Acima disso a imagem nem é decodificada (proteção contra "bombas" de pixels).</summary>
    public const ulong PixelsMaximos = 250_000_000;

    /// <summary>Lado máximo enviado ao OCR: ~100 MB de memória por imagem no pior caso.</summary>
    private const uint LadoMaximo = 5000;

    public static async Task<string> ConverterAsync(string caminho, CancellationToken ct)
    {
        var motor = OcrEngine.TryCreateFromUserProfileLanguages()
                    ?? throw new ConversaoException("o Windows não tem nenhum idioma com OCR instalado.");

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
        var lado = Math.Min(LadoMaximo, OcrEngine.MaxImageDimension);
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
        var resultado = await motor.RecognizeAsync(imagem).AsTask(ct).ConfigureAwait(false);

        var linhas = resultado.Lines.Select(l => Md.Escapar(l.Text)).Where(t => !string.IsNullOrWhiteSpace(t)).ToList();
        var titulo = $"# {Md.Escapar(Path.GetFileNameWithoutExtension(caminho))}\n\n";
        return linhas.Count == 0
            ? titulo + "*(nenhum texto encontrado na imagem)*\n"
            : titulo + string.Join("\n\n", linhas) + "\n"; // linha vazia: cada linha fica separada ao exibir
    }
}
