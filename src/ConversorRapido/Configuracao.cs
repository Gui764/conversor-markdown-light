using System.Text.Json;

namespace ConversorRapido;

/// <summary>Preferências salvas em %APPDATA%\ConversorMarkdownLight\config.json.</summary>
internal sealed class Configuracao
{
    public bool UsarPasta { get; set; }
    public string PastaSaida { get; set; } = "";

    public static string Pasta { get; } = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "ConversorMarkdownLight");

    private static string Arquivo => Path.Combine(Pasta, "config.json");

    /// <summary>Onde o programa guardava a configuração quando se chamava "Conversor Rápido".</summary>
    private static string ArquivoAntigo => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "ConversorRapido", "config.json");

    /// <summary>Lê a configuração; campo ausente, de tipo errado ou arquivo estragado vira o padrão.</summary>
    public static Configuracao Carregar()
    {
        var config = new Configuracao();
        try
        {
            // Sem configuração no nome novo: aproveita a do nome antigo, se houver.
            var origem = File.Exists(Arquivo) || !File.Exists(ArquivoAntigo) ? Arquivo : ArquivoAntigo;
            using var doc = JsonDocument.Parse(File.ReadAllText(origem));
            var raiz = doc.RootElement;
            if (raiz.ValueKind != JsonValueKind.Object)
                return config;
            if (raiz.TryGetProperty(nameof(UsarPasta), out var usar)
                && usar.ValueKind is JsonValueKind.True or JsonValueKind.False)
                config.UsarPasta = usar.GetBoolean();
            if (raiz.TryGetProperty(nameof(PastaSaida), out var pasta) && pasta.ValueKind == JsonValueKind.String)
                config.PastaSaida = pasta.GetString() ?? "";
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or JsonException)
        {
            // Primeira execução ou arquivo estragado: segue com o padrão.
        }
        return config;
    }

    /// <summary>Grava de forma atômica (temporário + troca). Devolve false se não conseguir.</summary>
    public bool Salvar()
    {
        var tmp = $"{Arquivo}.{Environment.ProcessId}.tmp";
        try
        {
            Directory.CreateDirectory(Pasta);
            // Gravação manual (sem reflexão) para funcionar no .exe publicado com trimming.
            using (var fluxo = File.Create(tmp))
            using (var json = new Utf8JsonWriter(fluxo, new JsonWriterOptions { Indented = true }))
            {
                json.WriteStartObject();
                json.WriteBoolean(nameof(UsarPasta), UsarPasta);
                json.WriteString(nameof(PastaSaida), PastaSaida);
                json.WriteEndObject();
            }
            File.Move(tmp, Arquivo, overwrite: true);
            return true;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            try
            {
                File.Delete(tmp);
            }
            catch (Exception e2) when (e2 is IOException or UnauthorizedAccessException)
            {
                // Melhor esforço.
            }
            return false;
        }
    }
}
