namespace ConversorRapido;

internal static class Program
{
    private static readonly object TravaDoLog = new();

    [STAThread]
    private static int Main(string[] args)
    {
        if (args.Length > 0 && args[0] == "--converter")
            return ModoLinhaDeComando(args);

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
        return 0;
    }

    /// <summary>
    /// Uso sem janela: <c>ConversorRapido.exe --converter &lt;pasta-de-saída&gt; &lt;arquivos…&gt;</c>.
    /// Grava os .md e um relatorio.txt na pasta de saída. Devolve 0 se tudo converteu, 1 se houve erro,
    /// 2 se os argumentos estão errados.
    /// </summary>
    private static int ModoLinhaDeComando(string[] args)
    {
        if (args.Length < 3)
            return 2;
        var saida = Path.GetFullPath(args[1]);
        Directory.CreateDirectory(saida);
        var relatorio = new System.Text.StringBuilder();
        var falhas = 0;
        var total = System.Diagnostics.Stopwatch.StartNew();
        foreach (var arquivo in args.Skip(2))
        {
            var relogio = System.Diagnostics.Stopwatch.StartNew();
            var r = Core.Conversor.ConverterAsync(arquivo, saida).GetAwaiter().GetResult();
            if (!r.Ok)
                falhas++;
            relatorio.Append(r.Ok ? "OK   " : "ERRO ")
                .Append($"{relogio.Elapsed.TotalMilliseconds,8:0} ms  ")
                .Append(Path.GetFileName(arquivo))
                .Append(r.Ok ? "" : "  →  " + r.Erro)
                .Append('\n');
        }
        relatorio.Append($"TOTAL {total.Elapsed.TotalMilliseconds:0} ms, {falhas} erro(s)\n");
        File.WriteAllText(Path.Combine(saida, "relatorio.txt"), relatorio.ToString());
        return falhas == 0 ? 0 : 1;
    }

    /// <summary>Acrescenta o erro em %APPDATA%\ConversorRapido\erros.log (melhor esforço).</summary>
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
            $"Aconteceu um erro inesperado:\n\n{ex.Message}\n\nOs detalhes foram salvos em:\n"
            + Path.Combine(Configuracao.Pasta, "erros.log"),
            "Conversor Rápido", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }
}
