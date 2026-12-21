using Windows.Graphics.Imaging;
using Windows.Media.Ocr;
using Windows.Storage;

namespace ConversorRapido.Core;

/// <summary>Imagens: OCR do próprio Windows, no idioma do usuário. Nada sai do computador.</summary>
internal static class Ocr
{
    public static async Task<string> ConverterAsync(string caminho, CancellationToken ct)
    {
        var motor = OcrEngine.TryCreateFromUserProfileLanguages()
                    ?? throw new ConversaoException("o Windows não tem nenhum idioma com OCR instalado.");

        var arquivo = await StorageFile.GetFileFromPathAsync(Path.GetFullPath(caminho)).AsTask(ct).ConfigureAwait(false);
        using var fluxo = await arquivo.OpenReadAsync().AsTask(ct).ConfigureAwait(false);
        var decodificador = await BitmapDecoder.CreateAsync(fluxo).AsTask(ct).ConfigureAwait(false);

        var transformacao = new BitmapTransform();
        var largura = decodificador.OrientedPixelWidth;
        var altura = decodificador.OrientedPixelHeight;
        var maior = Math.Max(largura, altura);
        if (maior > OcrEngine.MaxImageDimension)
        {
            // O OCR do Windows recusa imagens maiores que MaxImageDimension: reduz mantendo a proporção.
            var escala = (double)OcrEngine.MaxImageDimension / maior;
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

        var linhas = resultado.Lines.Select(l => l.Text).Where(t => !string.IsNullOrWhiteSpace(t)).ToList();
        var titulo = $"# {Path.GetFileNameWithoutExtension(caminho)}\n\n";
        return linhas.Count == 0
            ? titulo + "*(nenhum texto encontrado na imagem)*\n"
            : titulo + string.Join("\n", linhas) + "\n";
    }
}
