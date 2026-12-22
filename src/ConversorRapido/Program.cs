namespace ConversorRapido;

internal static class Program
{
    private static readonly object TravaDoLog = new();

    [STAThread]
    private static int Main(string[] args)
    {
        if (args.Length > 0 && args[0] == "--converter")
            return ModoLinhaDeComando(args);
        if (args.Length > 0 && args[0].StartsWith("--", StringComparison.Ordinal))
            return MostrarUso();

        ApplicationConfiguration.Initialize();
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) => MostrarErro(e.Exception);
        AppDomain.CurrentDomain.UnhandledException += (_, e) =>
        {
            if (e.ExceptionObject is Exception ex)
                RegistrarErro(ex);
        };

        var janela = new JanelaPrincipal();
        if (args.Length > 0)
            janela.Shown += (_, _) => janela.Receber(args);
        Application.Run(janela);
        return CodigoOk;
    }

    /// <summary>
    /// Uso sem janela: <c>ConversorMarkdownLight.exe --converter &lt;pasta-de-saída&gt; &lt;arquivos…&gt;</c>.
    /// Grava os .md e um relatorio.txt na pasta de saída. Devolve 0 se tudo converteu, 1 se houve erro,
    /// 2 se os argumentos estão errados.
    /// </summary>
    private const int CodigoOk = 0;
    private const int CodigoComErros = 1;
    private const int CodigoUsoErrado = 2;

    private const string Uso =
        "Uso sem janela:\n\n  ConversorMarkdownLight.exe --converter <pasta-de-saída> <arquivo1> <arquivo2> ...\n\n"
        + "Grava os .md e um relatorio.txt na pasta de saída (sem sobrescrever nada).\n"
        + "Código de saída: 0 = tudo convertido, 1 = algum erro, 2 = uso incorreto.";

    private const int ConsoleDoProcessoPai = -1; // ATTACH_PARENT_PROCESS

    [System.Runtime.InteropServices.DllImport("kernel32.dll")]
    private static extern bool AttachConsole(int processo);

    /// <summary>
    /// É um WinExe: se foi chamado de um terminal, escreve o uso lá (não trava scripts);
    /// senão, mostra numa caixa de mensagem.
    /// </summary>
    private static int MostrarUso(string? problema = null)
    {
        var texto = (problema is null ? "" : problema + "\n\n") + Uso;
        if (AttachConsole(ConsoleDoProcessoPai))
        {
            Console.Error.WriteLine("\n" + texto);
            return CodigoUsoErrado;
        }
        ApplicationConfiguration.Initialize();
        MessageBox.Show(texto, "Conversor Markdown Light", MessageBoxButtons.OK, MessageBoxIcon.Information);
        return CodigoUsoErrado;
    }

    /// <summary>
    /// Uso sem janela: <c>ConversorMarkdownLight.exe --converter &lt;pasta-de-saída&gt; &lt;arquivos…&gt;</c>.
    /// Cada arquivo é isolado: um erro inesperado num deles vai para o relatório e o lote continua.
    /// </summary>
    private static int ModoLinhaDeComando(string[] args)
    {
        if (args.Length < 3)
            return MostrarUso(args.Length == 2 ? "Faltam os arquivos para converter." : "Faltam a pasta de saída e os arquivos.");

        string saida;
        try
        {
            saida = Path.GetFullPath(args[1]);
            if (File.Exists(saida))
                return MostrarUso($"A pasta de saída é um arquivo que já existe:\n{saida}");
            Directory.CreateDirectory(saida);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException
                                       or NotSupportedException)
        {
            return MostrarUso($"Não foi possível usar a pasta de saída:\n{e.Message}");
        }

        var relatorio = new System.Text.StringBuilder();
        var falhas = 0;
        var total = System.Diagnostics.Stopwatch.StartNew();
        foreach (var arquivo in args.Skip(2))
        {
            var relogio = System.Diagnostics.Stopwatch.StartNew();
            Core.Resultado r;
            try
            {
                r = Core.Conversor.ConverterAsync(arquivo, saida).GetAwaiter().GetResult();
            }
            catch (Exception e)
            {
                // Defeito inesperado num arquivo não pode derrubar o lote nem sumir com o relatório.
                RegistrarErro(e);
                r = new Core.Resultado(arquivo, null, "erro inesperado: " + e.Message);
            }
            if (!r.Ok)
                falhas++;
            relatorio.Append(r.Ok ? "OK   " : "ERRO ")
                .Append($"{relogio.Elapsed.TotalMilliseconds,8:0} ms  ")
                .Append(Path.GetFileName(arquivo))
                .Append(r.Ok ? "  →  " + Path.GetFileName(r.Destino) : "  →  " + r.Erro)
                .Append('\n');
        }
        relatorio.Append($"TOTAL {total.Elapsed.TotalMilliseconds:0} ms, {falhas} erro(s)\n");

        try
        {
            Core.Conversor.GravarSemSobrescrever("relatorio", saida, relatorio.ToString(), ".txt");
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            RegistrarErro(e);
            return CodigoComErros;
        }
        return falhas == 0 ? CodigoOk : CodigoComErros;
    }

    /// <summary>Acrescenta o erro em %APPDATA%\ConversorMarkdownLight\erros.log (melhor esforço).</summary>
    internal static void RegistrarErro(Exception ex)
    {
        try
        {
            lock (TravaDoLog)
            {
                Directory.CreateDirectory(Configuracao.Pasta);
                File.AppendAllText(Path.Combine(Configuracao.Pasta, "erros.log"),
                    $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {ex}\n\n");
            }
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            // Sem onde registrar: a mensagem na tela ainda aparece.
        }
    }

    private static void MostrarErro(Exception ex)
    {
        RegistrarErro(ex);
        MessageBox.Show(
            $"Aconteceu um erro inesperado:\n\n{(string.IsNullOrWhiteSpace(ex.Message) ? ex.GetType().Name : ex.Message)}"
            + "\n\nOs detalhes foram salvos em:\n"
            + Path.Combine(Configuracao.Pasta, "erros.log"),
            "Conversor Markdown Light", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }
}
