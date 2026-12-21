using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using ConversorRapido.Core;
using Microsoft.Win32;

namespace ConversorRapido;

internal enum Situacao { Fila, Andamento, Pronto, Erro }

internal sealed class ItemDaFila
{
    public required string Caminho { get; init; }
    public Situacao Situacao { get; set; }
    public string? Destino { get; set; }
    public string? Erro { get; set; }
}

/// <summary>Janela única: fila de arquivos, prévia, pasta de saída e ações.</summary>
internal sealed class JanelaPrincipal : Form
{
    private const int LimitePrevia = 200 * 1024;
    private const int ProfundidadeMaxima = 32;
    private const int AtributoTituloEscuro = 20; // DWMWA_USE_IMMERSIVE_DARK_MODE
    private const int ArquivosMaximosPorVez = 20_000;

    private static readonly HashSet<string> LixoDoSistema =
        new(StringComparer.OrdinalIgnoreCase) { "desktop.ini", "thumbs.db", ".ds_store" };

    private readonly Configuracao _config = Configuracao.Carregar();
    private readonly HashSet<string> _naFila = new(StringComparer.OrdinalIgnoreCase);
    private CancellationTokenSource? _cancelar;
    private bool _ocupado;
    private bool _fecharAoTerminar;
    private int _lendoPastas;
    private string? _ultimoMd;

    private readonly Label _titulo = new() { Text = "Conversor Rápido", AutoSize = true };
    private readonly Label _subtitulo = new() { AutoSize = true };
    private readonly ListView _lista = new()
    {
        View = View.Details,
        FullRowSelect = true,
        HideSelection = false,
        ShowItemToolTips = true,
        Dock = DockStyle.Fill,
        AllowDrop = true,
        BorderStyle = BorderStyle.FixedSingle,
        OwnerDraw = true,
    };
    private readonly Label _rotuloPrevia = new() { Text = "Prévia", AutoSize = true, Padding = new Padding(0, 0, 0, 4) };
    private readonly TextBox _previa = new()
    {
        Multiline = true,
        ReadOnly = true,
        ScrollBars = ScrollBars.Vertical,
        Dock = DockStyle.Fill,
        Font = new Font("Consolas", 10f),
        BorderStyle = BorderStyle.FixedSingle,
        AllowDrop = true,
    };
    private readonly Button _btnArquivos = Botao("Adicionar arquivos…");
    private readonly Button _btnPasta = Botao("Adicionar pasta…");
    private readonly Button _btnRemover = Botao("Remover");
    private readonly Button _btnLimpar = Botao("Limpar lista");
    private readonly CheckBox _chkPasta = new() { Text = "Salvar tudo nesta pasta:", AutoSize = true, Margin = new Padding(0, 7, 6, 0) };
    private readonly TextBox _txtPasta = new() { Width = 460, Margin = new Padding(0, 4, 6, 0) };
    private readonly Button _btnEscolher = Botao("Escolher…");
    private readonly ProgressBar _barra = new() { Dock = DockStyle.Fill, Height = 18, Margin = new Padding(0, 6, 12, 6) };
    private readonly Label _status = new()
    {
        AutoSize = false,
        AutoEllipsis = true,
        Dock = DockStyle.Fill,
        Text = "Pronto.",
        TextAlign = ContentAlignment.MiddleLeft,
    };
    private readonly ToolTip _dica = new();
    private readonly Button _btnConverter = Botao("Converter");
    private readonly Button _btnAbrirPasta = Botao("Abrir pasta dos convertidos");
    private readonly Button _btnCopiar = Botao("Copiar Markdown");
    private readonly Button _btnAbrir = Botao("Abrir .md");
    private readonly SplitContainer _divisao = new() { Dock = DockStyle.Fill };

    private static readonly Color AzulDestaque = Color.FromArgb(0, 103, 192);

    private Color _corTexto, _corSecundaria, _corBorda, _corCabecalho, _corVerde, _corVermelho, _corBotaoDesativado;

    /// <summary>Desativado, o botão fica cinza: azul com texto apagado tinha pouco contraste.</summary>
    private void PintarBotaoConverter()
    {
        _btnConverter.BackColor = _btnConverter.Enabled ? AzulDestaque : _corBotaoDesativado;
        _btnConverter.ForeColor = _btnConverter.Enabled ? Color.White : _corSecundaria;
    }

    public JanelaPrincipal()
    {
        Text = "Conversor Rápido";
        Font = new Font("Segoe UI", 10f);
        ClientSize = new Size(1120, 700);
        MinimumSize = new Size(820, 520);
        StartPosition = FormStartPosition.CenterScreen;
        AllowDrop = true;
        KeyPreview = true;

        MontarLayout();
        LigarEventos();
        AplicarTema();

        _chkPasta.Checked = _config.UsarPasta;
        _txtPasta.Text = _config.PastaSaida;
        AtualizarBotoes();
    }

    private static Button Botao(string texto) => new()
    {
        Text = texto,
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
        FlatStyle = FlatStyle.Flat,
        Padding = new Padding(10, 4, 10, 4),
        Margin = new Padding(0, 0, 8, 0),
        UseVisualStyleBackColor = false,
    };

    // ---------------------------------------------------------------- layout

    private void MontarLayout()
    {
        _titulo.Font = new Font("Segoe UI Semibold", 16f);
        _subtitulo.Text = "Arraste arquivos ou pastas para a lista.  "
                          + "Word, Excel, PowerPoint, PDF, HTML, CSV, JSON, XML, TXT e imagens (OCR).";
        _dica.SetToolTip(_subtitulo, "Extensões: "
                                     + string.Join(" ", Conversor.Extensoes.Select(e => e.TrimStart('.')).Order()));
        _subtitulo.Margin = new Padding(3, 0, 3, 10);

        _lista.Columns.Add("Arquivo", 210);
        _lista.Columns.Add("Pasta", 150);
        _lista.Columns.Add("Situação", 260);

        var painelPrevia = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
        painelPrevia.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        painelPrevia.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        painelPrevia.Controls.Add(_rotuloPrevia, 0, 0);
        painelPrevia.Controls.Add(_previa, 0, 1);
        _divisao.Panel1.Controls.Add(_lista);
        _divisao.Panel2.Controls.Add(painelPrevia);
        _divisao.Panel2.Padding = new Padding(8, 0, 0, 0);

        var barraDeCima = Fluxo(_btnArquivos, _btnPasta, _btnRemover, _btnLimpar);
        barraDeCima.Margin = new Padding(0, 0, 0, 8);

        var saida = Fluxo(_chkPasta, _txtPasta, _btnEscolher);
        saida.Margin = new Padding(0, 10, 0, 0);

        var progresso = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, AutoSize = true };
        progresso.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40));
        progresso.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60));
        progresso.Controls.Add(_barra, 0, 0);
        progresso.Controls.Add(_status, 1, 0);

        _btnConverter.Font = new Font("Segoe UI Semibold", 10.5f);
        _btnConverter.Padding = new Padding(22, 6, 22, 6);
        var acoes = Fluxo(_btnConverter, _btnAbrirPasta, _btnCopiar, _btnAbrir);
        acoes.Margin = new Padding(0, 8, 0, 0);

        var raiz = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(14) };
        for (var i = 0; i < 7; i++)
            raiz.RowStyles.Add(i == 3 ? new RowStyle(SizeType.Percent, 100) : new RowStyle(SizeType.AutoSize));
        raiz.Controls.Add(_titulo, 0, 0);
        raiz.Controls.Add(_subtitulo, 0, 1);
        raiz.Controls.Add(barraDeCima, 0, 2);
        raiz.Controls.Add(_divisao, 0, 3);
        raiz.Controls.Add(saida, 0, 4);
        raiz.Controls.Add(progresso, 0, 5);
        raiz.Controls.Add(acoes, 0, 6);
        Controls.Add(raiz);
    }

    private static FlowLayoutPanel Fluxo(params Control[] controles)
    {
        var f = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
        f.Controls.AddRange(controles);
        return f;
    }

    private void LigarEventos()
    {
        Load += (_, _) => _divisao.SplitterDistance = (int)(_divisao.Width * 0.58);
        _lista.Resize += (_, _) => AjustarUltimaColuna();

        foreach (var alvo in new Control[] { this, _lista, _previa })
        {
            alvo.DragEnter += (_, e) =>
                e.Effect = e.Data?.GetDataPresent(DataFormats.FileDrop) == true && !_ocupado
                    ? DragDropEffects.Copy
                    : DragDropEffects.None;
            alvo.DragDrop += (_, e) =>
            {
                if (e.Data?.GetData(DataFormats.FileDrop) is string[] caminhos && !_ocupado)
                    Receber(caminhos);
            };
        }

        _lista.DrawColumnHeader += DesenharCabecalho;
        _lista.DrawItem += (_, e) => e.DrawDefault = true;
        _lista.DrawSubItem += (_, e) => e.DrawDefault = true;
        _lista.SelectedIndexChanged += (_, _) => SelecionouItem();
        _lista.DoubleClick += (_, _) => AbrirMd();

        _btnArquivos.Click += (_, _) => EscolherArquivos();
        _btnPasta.Click += (_, _) => EscolherPastaParaAdicionar();
        _btnRemover.Click += (_, _) => RemoverSelecionados();
        _btnLimpar.Click += (_, _) => LimparLista();
        _btnEscolher.Click += (_, _) => EscolherPastaDeSaida();
        _chkPasta.CheckedChanged += (_, _) => AtualizarBotoes();
        _txtPasta.TextChanged += (_, _) => AtualizarBotoes();
        _btnConverter.Click += ClicouConverter;
        _btnAbrirPasta.Click += (_, _) => AbrirPasta();
        _btnCopiar.Click += (_, _) => CopiarMd();
        _btnAbrir.Click += (_, _) => AbrirMd();

        KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Delete && _lista.Focused)
                RemoverSelecionados();
            else if (e.Control && e.KeyCode == Keys.O && !_ocupado)
                EscolherArquivos();
        };

        SystemEvents.UserPreferenceChanged += PreferenciaMudou;
    }

    private void AjustarUltimaColuna()
    {
        if (_lista.Columns.Count < 3 || _lista.ClientSize.Width <= 0)
            return;
        // Medido: se a barra vertical surge com as colunas ainda largas, o ListView liga a rolagem
        // horizontal e não a desliga mais, mesmo estreitando a coluna depois. Por isso a largura da
        // barra é descontada ANTES, assim que há mais itens do que cabem (chamado dentro do
        // BeginUpdate ao adicionar). A folga de 2 pixels fica no cabeçalho, que tem tema escuro.
        const int Folga = 2;
        var barra = !BarraVerticalVisivel() && MaisItensDoQueCabem() ? SystemInformation.VerticalScrollBarWidth : 0;
        var resto = _lista.ClientSize.Width - _lista.Columns[0].Width - _lista.Columns[1].Width - barra - Folga;
        _lista.Columns[2].Width = Math.Max(120, resto);
    }

    private const int EstiloDaJanela = -16;          // GWL_STYLE
    private const int ComBarraVertical = 0x00200000; // WS_VSCROLL

    [DllImport("user32.dll")]
    private static extern int GetWindowLong(IntPtr hwnd, int indice);

    private bool BarraVerticalVisivel() => (GetWindowLong(_lista.Handle, EstiloDaJanela) & ComBarraVertical) != 0;

    /// <summary>As linhas passam da altura visível (então a barra vertical vai aparecer).</summary>
    private bool MaisItensDoQueCabem()
    {
        if (_lista.Items.Count == 0 || _lista.TopItem is not { } primeira)
            return false;
        var linha = _lista.GetItemRect(primeira.Index);  // o topo da primeira linha visível = altura do cabeçalho
        return linha.Height > 0 && _lista.Items.Count * linha.Height > _lista.ClientSize.Height - linha.Top;
    }

    /// <summary>Ajusta de novo depois que o ListView terminar o layout (barra vertical já decidida).</summary>
    private void AjustarUltimaColunaDepois()
    {
        if (IsHandleCreated)
            BeginInvoke(AjustarUltimaColuna);
    }

    // ---------------------------------------------------------------- tema

    private void PreferenciaMudou(object? sender, UserPreferenceChangedEventArgs e)
    {
        if (e.Category is not (UserPreferenceCategory.General or UserPreferenceCategory.Color) || !IsHandleCreated)
            return;
        try
        {
            BeginInvoke(AplicarTema);
        }
        catch (InvalidOperationException)
        {
            // A janela fechou entre a checagem e o BeginInvoke: não há o que pintar.
        }
    }

    private static bool SistemaEscuro()
    {
        using var chave = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize");
        return chave?.GetValue("AppsUseLightTheme") is int valor && valor == 0;
    }

    private void AplicarTema()
    {
        var escuro = SistemaEscuro();
        var fundo = escuro ? Color.FromArgb(32, 32, 32) : Color.FromArgb(243, 243, 243);
        var superficie = escuro ? Color.FromArgb(43, 43, 43) : Color.White;
        _corTexto = escuro ? Color.FromArgb(240, 240, 240) : Color.FromArgb(28, 28, 28);
        _corSecundaria = escuro ? Color.FromArgb(170, 170, 170) : Color.FromArgb(96, 96, 96);
        _corBorda = escuro ? Color.FromArgb(75, 75, 75) : Color.FromArgb(200, 200, 200);
        _corCabecalho = escuro ? Color.FromArgb(50, 50, 50) : Color.FromArgb(235, 235, 235);
        _corVerde = escuro ? Color.FromArgb(108, 203, 95) : Color.FromArgb(16, 124, 16);
        _corVermelho = escuro ? Color.FromArgb(255, 153, 164) : Color.FromArgb(196, 43, 28);

        BackColor = fundo;
        ForeColor = _corTexto;
        Pintar(this, fundo, superficie);
        _subtitulo.ForeColor = _corSecundaria;
        _status.ForeColor = _corSecundaria;
        _rotuloPrevia.ForeColor = _corSecundaria;

        _corBotaoDesativado = escuro ? Color.FromArgb(58, 58, 58) : Color.FromArgb(210, 210, 210);
        PintarBotaoConverter();
        _btnConverter.FlatAppearance.BorderSize = 0;
        _btnConverter.FlatAppearance.MouseOverBackColor = Color.FromArgb(0, 90, 170);

        foreach (ListViewItem linha in _lista.Items)
            Colorir(linha);

        if (IsHandleCreated)
            AplicarTemaNativo(escuro);
        _lista.Invalidate();
    }

    private void Pintar(Control pai, Color fundo, Color superficie)
    {
        foreach (Control c in pai.Controls)
        {
            switch (c)
            {
                case Button b:
                    b.BackColor = superficie;
                    b.ForeColor = _corTexto;
                    b.FlatAppearance.BorderColor = _corBorda;
                    b.FlatAppearance.BorderSize = 1;
                    break;
                case TextBox or ListView:
                    c.BackColor = superficie;
                    c.ForeColor = _corTexto;
                    break;
                default:
                    c.BackColor = fundo;
                    c.ForeColor = _corTexto;
                    break;
            }
            Pintar(c, fundo, superficie);
        }
    }

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        AplicarTemaNativo(SistemaEscuro());
    }

    private void AplicarTemaNativo(bool escuro)
    {
        var ligado = escuro ? 1 : 0;
        _ = DwmSetWindowAttribute(Handle, AtributoTituloEscuro, ref ligado, sizeof(int));
        var tema = escuro ? "DarkMode_Explorer" : "Explorer";
        _ = SetWindowTheme(_lista.Handle, tema, null);
        _ = SetWindowTheme(_previa.Handle, tema, null);
        // O cabeçalho é desenhado por nós só até a última coluna; a sobra à direita é pintada
        // pelo tema do próprio cabeçalho, que precisa ser escuro também.
        var cabecalho = SendMessage(_lista.Handle, ObterCabecalho, IntPtr.Zero, IntPtr.Zero);
        if (cabecalho != IntPtr.Zero)
            _ = SetWindowTheme(cabecalho, escuro ? "DarkMode_ItemsView" : "ItemsView", null);
    }

    private const int ObterCabecalho = 0x101F; // LVM_GETHEADER

    [DllImport("user32.dll")]
    private static extern IntPtr SendMessage(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam);

    private void DesenharCabecalho(object? sender, DrawListViewColumnHeaderEventArgs e)
    {
        using var fundo = new SolidBrush(_corCabecalho);
        e.Graphics.FillRectangle(fundo, e.Bounds);
        TextRenderer.DrawText(e.Graphics, e.Header?.Text, _lista.Font, Rectangle.Inflate(e.Bounds, -6, 0), _corTexto,
            TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
        using var traco = new Pen(_corBorda);
        e.Graphics.DrawLine(traco, e.Bounds.Right - 1, e.Bounds.Top + 4, e.Bounds.Right - 1, e.Bounds.Bottom - 4);
        e.Graphics.DrawLine(traco, e.Bounds.Left, e.Bounds.Bottom - 1, e.Bounds.Right, e.Bounds.Bottom - 1);
    }

    [DllImport("dwmapi.dll")]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int atributo, ref int valor, int tamanho);

    [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)]
    private static extern int SetWindowTheme(IntPtr hwnd, string? app, string? lista);

    // ---------------------------------------------------------------- fila

    /// <summary>Recebe arquivos e pastas (arrastados, escolhidos ou da linha de comando).</summary>
    public async void Receber(IReadOnlyList<string> caminhos)
    {
        try
        {
            var arquivos = caminhos.Where(File.Exists).ToList();
            var pastas = caminhos.Where(Directory.Exists).ToList();
            var ignorados = arquivos.Count(a => !Conversor.Suportado(a));
            var adicionados = Adicionar(arquivos.Where(Conversor.Suportado));
            var cortou = false;

            if (pastas.Count > 0)
            {
                _lendoPastas++;
                Status("Lendo pastas…");
                AtualizarBotoes();
                try
                {
                    var (achados, ign, parou) = await Task.Run(() => ListarArquivos(pastas, ArquivosMaximosPorVez));
                    adicionados += Adicionar(achados);
                    ignorados += ign;
                    cortou = parou;
                }
                finally
                {
                    _lendoPastas--;
                    AtualizarBotoes();
                }
            }

            var msg = $"{adicionados} arquivo(s) adicionado(s)";
            if (ignorados > 0)
                msg += $"; {ignorados} ignorado(s) (formato não suportado)";
            if (cortou)
                msg += $". A pasta tem mais de {ArquivosMaximosPorVez:N0} arquivos: só os primeiros entraram na fila";
            Status(msg + ".");
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException
                                       or NotSupportedException)
        {
            Status("Não foi possível ler: " + e.Message);
        }
    }

    /// <summary>Varre pastas (com subpastas) atrás de arquivos suportados, pulando lixo do sistema e .md.</summary>
    /// <remarks>Para no <paramref name="maximo"/>: arrastar "C:\" não varre o disco inteiro.</remarks>
    internal static (List<string> Achados, int Ignorados, bool Cortou) ListarArquivos(
        IEnumerable<string> pastas, int maximo)
    {
        var opcoes = new EnumerationOptions
        {
            RecurseSubdirectories = true,
            IgnoreInaccessible = true,
            MaxRecursionDepth = ProfundidadeMaxima,
            AttributesToSkip = FileAttributes.Hidden | FileAttributes.System,
        };
        var achados = new List<string>();
        var ignorados = 0;
        foreach (var pasta in pastas)
        {
            foreach (var arq in Directory.EnumerateFiles(pasta, "*", opcoes))
            {
                var nome = Path.GetFileName(arq);
                if (LixoDoSistema.Contains(nome) || nome.StartsWith("~$", StringComparison.Ordinal)
                    || nome.StartsWith('.') || Path.GetExtension(nome).Equals(".md", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (!Conversor.Suportado(arq))
                {
                    ignorados++;
                    continue;
                }
                if (achados.Count == maximo)
                    return (achados, ignorados, true);
                achados.Add(arq);
            }
        }
        return (achados, ignorados, false);
    }

    private int Adicionar(IEnumerable<string> caminhos)
    {
        var n = 0;
        _lista.BeginUpdate();
        try
        {
            foreach (var c in caminhos)
            {
                var completo = Path.GetFullPath(c);
                if (!_naFila.Add(completo))
                    continue;
                var item = new ItemDaFila { Caminho = completo };
                var linha = new ListViewItem(Path.GetFileName(completo)) { Tag = item, ToolTipText = completo };
                linha.SubItems.Add(Path.GetDirectoryName(completo) ?? "");
                linha.SubItems.Add("");
                _lista.Items.Add(linha);
                Mostrar(linha, Situacao.Fila);
                n++;
            }
        }
        finally
        {
            AjustarUltimaColuna(); // antes de redesenhar: a coluna já estreita quando a barra vertical surgir
            _lista.EndUpdate();
        }
        AjustarUltimaColunaDepois();
        AtualizarBotoes();
        return n;
    }

    private static ItemDaFila ItemDe(ListViewItem linha) => (ItemDaFila)linha.Tag!;

    private void Mostrar(ListViewItem linha, Situacao situacao)
    {
        var item = ItemDe(linha);
        item.Situacao = situacao;
        linha.SubItems[2].Text = situacao switch
        {
            Situacao.Fila => "Na fila",
            Situacao.Andamento => "Convertendo…",
            Situacao.Pronto => "Pronto → " + Path.GetFileName(item.Destino),
            _ => "Erro: " + item.Erro,
        };
        linha.ToolTipText = situacao == Situacao.Erro ? $"{item.Caminho}\n{item.Erro}" : item.Caminho;
        Colorir(linha);
    }

    private void Colorir(ListViewItem linha) =>
        linha.ForeColor = ItemDe(linha).Situacao switch
        {
            Situacao.Pronto => _corVerde,
            Situacao.Erro => _corVermelho,
            _ => _corTexto,
        };

    private void RemoverSelecionados()
    {
        if (_ocupado || _lendoPastas > 0)
            return;
        _lista.BeginUpdate();
        foreach (ListViewItem linha in _lista.SelectedItems)
        {
            _naFila.Remove(ItemDe(linha).Caminho);
            _lista.Items.Remove(linha);
        }
        _lista.EndUpdate();
        AjustarUltimaColunaDepois(); // sem a barra vertical, a coluna volta a ocupar o espaço
        DepoisDeMudarALista();
    }

    private void LimparLista()
    {
        if (_ocupado || _lendoPastas > 0)
            return;
        _lista.Items.Clear();
        _naFila.Clear();
        DepoisDeMudarALista();
    }

    private void DepoisDeMudarALista()
    {
        _ultimoMd = _lista.Items.Cast<ListViewItem>().Select(ItemDe)
            .LastOrDefault(i => i.Situacao == Situacao.Pronto)?.Destino;
        if (_ultimoMd is null)
        {
            _previa.Clear();
            _rotuloPrevia.Text = "Prévia";
        }
        AtualizarBotoes();
    }

    // ---------------------------------------------------------------- conversão

    private async void ClicouConverter(object? sender, EventArgs e)
    {
        if (_ocupado)
        {
            _cancelar?.Cancel();
            Status("Cancelando…");
            AtualizarBotoes();
            return;
        }

        var pendentes = _lista.Items.Cast<ListViewItem>()
            .Where(l => ItemDe(l).Situacao is Situacao.Fila or Situacao.Erro)
            .ToList();
        if (pendentes.Count == 0)
            return;

        string? pasta = null;
        if (_chkPasta.Checked)
        {
            pasta = _txtPasta.Text.Trim();
            if (pasta.Length == 0 || !Path.IsPathFullyQualified(pasta))
            {
                MessageBox.Show(this, "Escolha uma pasta válida para salvar os arquivos convertidos.",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }
        _config.UsarPasta = _chkPasta.Checked;
        _config.PastaSaida = _txtPasta.Text.Trim();
        _config.Salvar();

        _ocupado = true;
        _cancelar = new CancellationTokenSource();
        var ct = _cancelar.Token;
        _barra.Value = 0;
        _barra.Maximum = pendentes.Count;
        AtualizarBotoes();
        Status($"Convertendo {pendentes.Count} arquivo(s)…");

        var relogio = Stopwatch.StartNew();
        int ok = 0, erros = 0;
        // Converte alguns arquivos ao mesmo tempo; as continuações voltam para a thread da janela,
        // então atualizar a lista aqui dentro é seguro.
        using var vagas = new SemaphoreSlim(Math.Clamp(Environment.ProcessorCount / 2, 1, 4));

        async Task Converter(ListViewItem linha)
        {
            try
            {
                await vagas.WaitAsync(ct);
            }
            catch (OperationCanceledException)
            {
                return;
            }
            try
            {
                var item = ItemDe(linha);
                Mostrar(linha, Situacao.Andamento);
                Resultado r;
                try
                {
                    r = await Task.Run(() => Conversor.ConverterAsync(item.Caminho, pasta, ct), CancellationToken.None);
                }
                catch (OperationCanceledException)
                {
                    Mostrar(linha, Situacao.Fila);
                    return;
                }
                catch (Exception ex)
                {
                    // Defeito inesperado num arquivo não pode derrubar a fila inteira.
                    Program.RegistrarErro(ex);
                    r = new Resultado(item.Caminho, null, "erro inesperado: " + ex.Message);
                }

                if (r.Ok)
                {
                    item.Destino = r.Destino;
                    item.Erro = null;
                    Mostrar(linha, Situacao.Pronto);
                    ok++;
                    _ultimoMd = r.Destino;
                    if (_lista.SelectedItems.Count == 0)
                        MostrarPrevia(r.Destino!);
                }
                else
                {
                    item.Erro = r.Erro;
                    Mostrar(linha, Situacao.Erro);
                    erros++;
                }
                _barra.Value = Math.Min(_barra.Maximum, _barra.Value + 1);
            }
            finally
            {
                vagas.Release();
            }
        }

        try
        {
            await Task.WhenAll(pendentes.Select(Converter));
        }
        finally
        {
            foreach (var linha in pendentes.Where(l => ItemDe(l).Situacao == Situacao.Andamento))
                Mostrar(linha, Situacao.Fila);
            _ocupado = false;
            _cancelar.Dispose();
            _cancelar = null;
            AtualizarBotoes();
            if (_fecharAoTerminar)
                BeginInvoke(Close);
        }

        var cancelados = pendentes.Count(l => ItemDe(l).Situacao == Situacao.Fila);
        var resumo = $"{ok} convertido(s), {erros} com erro";
        if (cancelados > 0)
            resumo += $", {cancelados} cancelado(s)";
        Status($"{resumo} em {relogio.Elapsed.TotalSeconds:0.0} s.");
    }

    // ---------------------------------------------------------------- prévia e ações

    private void SelecionouItem()
    {
        if (_lista.SelectedItems.Count == 1)
        {
            var item = ItemDe(_lista.SelectedItems[0]);
            if (item.Situacao == Situacao.Pronto && item.Destino is not null)
                MostrarPrevia(item.Destino);
            else if (item.Situacao == Situacao.Erro)
            {
                _rotuloPrevia.Text = "Erro — " + Path.GetFileName(item.Caminho);
                _previa.Text = $"Não foi possível converter:\r\n\r\n{item.Erro}";
            }
        }
        AtualizarBotoes();
    }

    private void MostrarPrevia(string md)
    {
        try
        {
            using var leitor = new StreamReader(md, Encoding.UTF8);
            var buffer = new char[LimitePrevia];
            var lidos = leitor.ReadBlock(buffer, 0, buffer.Length);
            var texto = new string(buffer, 0, lidos);
            if (!leitor.EndOfStream)
                texto += "\n\n… (prévia cortada; abra o arquivo para ver tudo)";
            _previa.Text = texto.Replace("\r\n", "\n").Replace("\n", "\r\n");
            _rotuloPrevia.Text = "Prévia — " + Path.GetFileName(md);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            _previa.Text = "Não foi possível ler a prévia: " + e.Message;
        }
    }

    private string? MdSelecionado()
    {
        switch (_lista.SelectedItems.Count)
        {
            case 0:
                return _ultimoMd;
            case 1:
                var item = ItemDe(_lista.SelectedItems[0]);
                return item.Situacao == Situacao.Pronto ? item.Destino : null;
            default:
                return null; // várias linhas: nenhuma ação age num arquivo que o usuário não escolheu
        }
    }

    private static string Explorer() =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "explorer.exe");

    private void AbrirMd()
    {
        if (MdSelecionado() is not { } md)
            return;
        try
        {
            Process.Start(new ProcessStartInfo(md) { UseShellExecute = true })?.Dispose();
        }
        catch (Win32Exception)
        {
            // Nenhum programa associado ao .md: mostra o arquivo no Explorer.
            MostrarNoExplorer(md);
        }
    }

    private void AbrirPasta()
    {
        if (MdSelecionado() is { } md && File.Exists(md))
            MostrarNoExplorer(md);
        else if (_chkPasta.Checked && Directory.Exists(_txtPasta.Text))
            Iniciar(Explorer(), $"\"{_txtPasta.Text.TrimEnd('\\')}\"");
    }

    private void MostrarNoExplorer(string arquivo) => Iniciar(Explorer(), $"/select,\"{arquivo}\"");

    private void Iniciar(string programa, string argumentos)
    {
        try
        {
            Process.Start(new ProcessStartInfo(programa, argumentos) { UseShellExecute = false })?.Dispose();
        }
        catch (Win32Exception e)
        {
            Status("Não foi possível abrir: " + e.Message);
        }
    }

    private void CopiarMd()
    {
        if (MdSelecionado() is not { } md)
            return;
        try
        {
            var texto = File.ReadAllText(md);
            if (texto.Length == 0)
            {
                Status("O arquivo está vazio; nada foi copiado.");
                return;
            }
            Clipboard.SetText(texto);
            Status($"Markdown de {Path.GetFileName(md)} copiado.");
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or ExternalException)
        {
            Status("Não foi possível copiar: " + e.Message);
        }
    }

    private void EscolherArquivos()
    {
        var filtro = string.Join(";", Conversor.Extensoes.Select(e => "*" + e));
        using var dialogo = new OpenFileDialog
        {
            Multiselect = true,
            Title = "Escolha os arquivos para converter",
            Filter = $"Formatos suportados|{filtro}|Todos os arquivos|*.*",
        };
        if (dialogo.ShowDialog(this) == DialogResult.OK)
            Receber(dialogo.FileNames);
    }

    private void EscolherPastaParaAdicionar()
    {
        using var dialogo = new FolderBrowserDialog
        {
            Description = "Escolha uma pasta: todos os arquivos suportados dentro dela entram na fila",
            UseDescriptionForTitle = true,
        };
        if (dialogo.ShowDialog(this) == DialogResult.OK)
            Receber([dialogo.SelectedPath]);
    }

    private void EscolherPastaDeSaida()
    {
        using var dialogo = new FolderBrowserDialog
        {
            Description = "Escolha onde salvar os arquivos .md",
            UseDescriptionForTitle = true,
            SelectedPath = Directory.Exists(_txtPasta.Text) ? _txtPasta.Text : "",
        };
        if (dialogo.ShowDialog(this) != DialogResult.OK)
            return;
        _txtPasta.Text = dialogo.SelectedPath;
        _chkPasta.Checked = true;
    }

    private void Status(string texto)
    {
        _status.Text = texto;
        _dica.SetToolTip(_status, texto);
    }

    private void AtualizarBotoes()
    {
        var temItens = _lista.Items.Count > 0;
        var temPendente = _lista.Items.Cast<ListViewItem>()
            .Any(l => ItemDe(l).Situacao is Situacao.Fila or Situacao.Erro);
        var livre = !_ocupado && _lendoPastas == 0;

        _btnConverter.Text = _ocupado ? "Cancelar" : "Converter";
        _btnConverter.Enabled = _ocupado ? _cancelar is { IsCancellationRequested: false } : livre && temPendente;
        PintarBotaoConverter();
        _btnArquivos.Enabled = _btnPasta.Enabled = !_ocupado;
        _btnRemover.Enabled = livre && _lista.SelectedItems.Count > 0;
        _btnLimpar.Enabled = livre && temItens;
        _chkPasta.Enabled = _txtPasta.Enabled = _btnEscolher.Enabled = !_ocupado;

        var md = MdSelecionado();
        _btnCopiar.Enabled = _btnAbrir.Enabled = md is not null;
        _btnAbrirPasta.Enabled = md is not null || (_chkPasta.Checked && Directory.Exists(_txtPasta.Text));
    }

    // ---------------------------------------------------------------- fechar

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        if (_ocupado && e.CloseReason != CloseReason.UserClosing)
        {
            // Desligamento ou logoff do Windows: não segura o sistema; cancela e deixa fechar.
            _cancelar?.Cancel();
        }
        else if (_ocupado)
        {
            if (!_fecharAoTerminar)
            {
                var resposta = MessageBox.Show(this, "A conversão ainda está em andamento. Cancelar e fechar?",
                    Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (resposta == DialogResult.No)
                {
                    e.Cancel = true;
                    return;
                }
            }
            // Espera os arquivos em andamento pararem (fecha sozinho no fim de ClicouConverter),
            // para nenhum temporário ficar para trás no meio de uma gravação.
            _fecharAoTerminar = true;
            _cancelar?.Cancel();
            Status("Cancelando e fechando…");
            AtualizarBotoes();
            e.Cancel = true;
            return;
        }
        _config.UsarPasta = _chkPasta.Checked;
        _config.PastaSaida = _txtPasta.Text.Trim();
        _config.Salvar();
        base.OnFormClosing(e);
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        SystemEvents.UserPreferenceChanged -= PreferenciaMudou;
        _dica.Dispose();
        base.OnFormClosed(e);
    }
}
