using System.IO.Compression;
using System.Text;
using ConversorRapido.Core;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OpenMcdf;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace ConversorRapido.Tests;

/// <summary>Formatos da v0.2.0: .ipynb, .epub, .zip, .msg e .xls.</summary>
public sealed class TestesNovosFormatos : IDisposable
{
    private readonly string _pasta = Directory.CreateTempSubdirectory("conversor-rapido-").FullName;

    public void Dispose() => Directory.Delete(_pasta, recursive: true);

    private string Caminho(string nome) => Path.Combine(_pasta, nome);

    private static Task<string> Md(string caminho) => Conversor.ParaMarkdownAsync(caminho);

    private static string Exemplo(string nome) => Path.Combine(AppContext.BaseDirectory, "Exemplos", nome);

    private static int PastasTemporariasDoZip() =>
        Directory.GetDirectories(Path.GetTempPath(), "conversor-light-zip-*").Length;

    // ---------- Notebook (.ipynb) ----------

    [Fact]
    public async Task Notebook_texto_codigo_e_raw_com_source_em_lista_e_em_string()
    {
        var arq = Caminho("análise.ipynb");
        await File.WriteAllTextAsync(arq, """
            {"cells": [
              {"cell_type": "markdown", "source": ["# Análise\n", "Texto com **negrito**."]},
              {"cell_type": "code", "source": "x = 1\nprint(x)", "outputs": [{"text": "SAIDA-NAO-ENTRA"}]},
              {"cell_type": "raw", "source": ["bruto"]},
              {"cell_type": "code", "source": []}
            ],
             "metadata": {"language_info": {"name": "R"}}, "nbformat": 4}
            """);

        var md = await Md(arq);

        Assert.Contains("# Análise\nTexto com **negrito**.", md);
        Assert.Contains("```r\nx = 1\nprint(x)\n```", md);
        Assert.Contains("```\nbruto\n```", md);
        Assert.DoesNotContain("SAIDA-NAO-ENTRA", md);
    }

    [Fact]
    public async Task Notebook_com_json_quebrado_ou_sem_celulas_tem_mensagem_propria()
    {
        var quebrado = Caminho("quebrado.ipynb");
        await File.WriteAllTextAsync(quebrado, "{\"cells\": [");
        var semCelulas = Caminho("sem-celulas.ipynb");
        await File.WriteAllTextAsync(semCelulas, "{\"nbformat\": 4}");

        Assert.Contains("JSON tem erros", (await Assert.ThrowsAsync<ConversaoException>(() => Md(quebrado))).Message);
        Assert.Contains("não tem a lista de células", (await Assert.ThrowsAsync<ConversaoException>(() => Md(semCelulas))).Message);
    }

    // ---------- Livro digital (.epub) ----------

    private static void CriarEpub(string arq, string opf, params (string Caminho, string Conteudo)[] capitulos)
    {
        using var zip = ZipFile.Open(arq, ZipArchiveMode.Create);
        void Escrever(string nome, string texto)
        {
            using var fluxo = new StreamWriter(zip.CreateEntry(nome).Open(), new UTF8Encoding(false));
            fluxo.Write(texto);
        }
        Escrever("mimetype", "application/epub+zip");
        Escrever("META-INF/container.xml", """
            <?xml version="1.0"?>
            <container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
              <rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles>
            </container>
            """);
        Escrever("OEBPS/content.opf", opf);
        foreach (var (caminho, conteudo) in capitulos)
            Escrever(caminho, conteudo);
    }

    private static string Capitulo(string titulo, string texto) => $$"""
        <?xml version="1.0" encoding="utf-8"?>
        <!DOCTYPE html>
        <html xmlns="http://www.w3.org/1999/xhtml"><head><title>TITULO-DA-ABA</title><style>p { color: red }</style></head>
        <body><h1>{{titulo}}</h1><p>{{texto}}</p></body></html>
        """;

    [Fact]
    public async Task Epub_metadados_no_topo_e_capitulos_na_ordem_do_spine()
    {
        var arq = Caminho("livro.epub");
        // O manifest lista o capítulo 2 antes; a ordem de leitura é a do spine.
        CriarEpub(arq, """
            <?xml version="1.0" encoding="utf-8"?>
            <package xmlns="http://www.idpf.org/2007/opf" version="3.0">
              <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
                <dc:title>Dom Casmurro</dc:title><dc:creator>Machado de Assis</dc:creator><dc:language>pt-BR</dc:language>
              </metadata>
              <manifest>
                <item id="c2" href="texto/cap%202.xhtml" media-type="application/xhtml+xml"/>
                <item id="c1" href="texto/cap1.xhtml" media-type="application/xhtml+xml"/>
              </manifest>
              <spine><itemref idref="c1"/><itemref idref="c2"/></spine>
            </package>
            """,
            ("OEBPS/texto/cap1.xhtml", Capitulo("Do título", "Uma noite destas, vindo da cidade.")),
            ("OEBPS/texto/cap 2.xhtml", Capitulo("Do livro", "Agora que expliquei o título.")));

        var md = await Md(arq);

        Assert.StartsWith("# Dom Casmurro\n\n**Autor:** Machado de Assis\n\n**Idioma:** pt-BR", md);
        Assert.True(md.IndexOf("Do título", StringComparison.Ordinal) < md.IndexOf("Do livro", StringComparison.Ordinal));
        Assert.Contains("Uma noite destas", md);
        Assert.DoesNotContain("TITULO-DA-ABA", md);
        Assert.DoesNotContain("color", md);
    }

    [Fact]
    public async Task Epub_com_dtd_malicioso_e_recusado_sem_expandir_entidades()
    {
        var arq = Caminho("bomba.epub");
        CriarEpub(arq, """
            <?xml version="1.0"?>
            <!DOCTYPE package [
              <!ENTITY a "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa">
              <!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;">
              <!ENTITY c "&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;">
              <!ENTITY d "&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;">
              <!ENTITY e "&d;&d;&d;&d;&d;&d;&d;&d;&d;&d;&d;&d;&d;&d;&d;&d;&d;&d;&d;&d;">
              <!ENTITY f "&e;&e;&e;&e;&e;&e;&e;&e;&e;&e;&e;&e;&e;&e;&e;&e;&e;&e;&e;&e;">
            ]>
            <package xmlns="http://www.idpf.org/2007/opf"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
              <dc:title>&f;</dc:title></metadata><manifest/><spine/></package>
            """);

        var erro = await Assert.ThrowsAsync<ConversaoException>(() => Md(arq));
        Assert.Contains("EPUB", erro.Message);
    }

    [Fact]
    public void Epub_caminho_do_capitulo_nao_sai_da_raiz_do_pacote()
    {
        Assert.Equal("OEBPS/texto/cap1.xhtml", Epub.Resolver("OEBPS/", "texto/cap1.xhtml#inicio"));
        Assert.Equal("estilo.css", Epub.Resolver("OEBPS/", "../../../estilo.css"));
        Assert.Equal("OEBPS/cap 2.xhtml", Epub.Resolver("OEBPS/", "cap%202.xhtml"));
    }

    // ---------- Compactado (.zip) ----------

    private static void Entrada(ZipArchive zip, string nome, byte[] conteudo)
    {
        using var fluxo = zip.CreateEntry(nome).Open();
        fluxo.Write(conteudo);
    }

    private static void Entrada(ZipArchive zip, string nome, string texto) => Entrada(zip, nome, Encoding.UTF8.GetBytes(texto));

    [Fact]
    public async Task Zip_converte_cada_arquivo_e_lista_os_ignorados()
    {
        var csv = Caminho("dados.csv");
        await File.WriteAllTextAsync(csv, "nome;cidade\nAna;Curitiba\n");
        var arq = Caminho("pacote.zip");
        using (var zip = ZipFile.Open(arq, ZipArchiveMode.Create))
        {
            zip.CreateEntryFromFile(csv, "planilhas/dados.csv");
            Entrada(zip, "notas.txt", "Lembrete importante");
            Entrada(zip, "quebrado.docx", "isto não é um docx");
            Entrada(zip, "interno.zip", "PK");
            Entrada(zip, "foto.psd", "x");
            Entrada(zip, "../fora.txt", "tentativa de escapar");
            Entrada(zip, "__MACOSX/._lixo.csv", "x");
            Entrada(zip, "~$temporario.docx", "x");
            Entrada(zip, "Thumbs.db", "x");
        }
        var antes = PastasTemporariasDoZip();

        var md = await Md(arq);

        Assert.Contains("## planilhas/dados.csv\n\n| nome | cidade |", md);
        Assert.Contains("## notas.txt\n\nLembrete importante", md);
        Assert.Contains("## quebrado.docx\n\n*(não convertido:", md);
        Assert.Contains("interno.zip (.zip dentro de .zip não é aberto)", md);
        Assert.Contains("foto.psd (formato não suportado)", md);
        Assert.Contains("../fora.txt (caminho suspeito", md);
        Assert.DoesNotContain("tentativa de escapar", md);
        Assert.DoesNotContain("lixo", md);
        Assert.DoesNotContain("temporario", md);
        Assert.DoesNotContain("Thumbs", md);
        Assert.False(File.Exists(Path.Combine(Path.GetTempPath(), "fora.txt")));
        Assert.Equal(antes, PastasTemporariasDoZip());
    }

    [Fact]
    public async Task Zip_bomb_e_recusado_antes_de_descompactar()
    {
        var arq = Caminho("bomba.zip");
        using (var zip = ZipFile.Open(arq, ZipArchiveMode.Create))
        {
            using var fluxo = zip.CreateEntry("zeros.txt", CompressionLevel.Fastest).Open();
            var bloco = new byte[Conversor.Megabyte];
            for (var i = 0; i <= Conversor.LimiteArquivo / Conversor.Megabyte; i++)
                fluxo.Write(bloco);
        }

        var erro = await Assert.ThrowsAsync<ConversaoException>(() => Md(arq));
        Assert.Contains("zip bomb", erro.Message);
    }

    [Fact]
    public async Task Zip_com_mais_de_mil_arquivos_converte_os_primeiros_e_avisa()
    {
        var arq = Caminho("muitos.zip");
        using (var zip = ZipFile.Open(arq, ZipArchiveMode.Create))
        {
            for (var i = 0; i <= Compactado.ArquivosMaximos; i++)
                Entrada(zip, $"nota{i:0000}.txt", $"texto {i}");
        }

        var md = await Md(arq);

        Assert.Contains("## nota0999.txt", md);
        Assert.DoesNotContain("## nota1000.txt", md);
        Assert.Contains("nota1000.txt (passou do limite de 1.000 arquivos)", md);
    }

    [Fact]
    public async Task Zip_apaga_a_pasta_temporaria_mesmo_quando_cancelado()
    {
        var arq = Caminho("cancelado.zip");
        using (var zip = ZipFile.Open(arq, ZipArchiveMode.Create))
        {
            for (var i = 0; i < 300; i++)
                Entrada(zip, $"nota{i}.txt", $"texto {i}");
        }
        var antes = PastasTemporariasDoZip();
        using var cancelar = new CancellationTokenSource(TimeSpan.FromMilliseconds(20));

        // Cancelado no meio ou não, a pasta temporária nunca pode ficar para trás.
        await Record.ExceptionAsync(() => Conversor.ParaMarkdownAsync(arq, cancelar.Token));

        Assert.Equal(antes, PastasTemporariasDoZip());
    }

    // ---------- E-mail do Outlook (.msg) ----------

    private static void CriarMsg(string arq, Dictionary<string, byte[]> streams, long? dataFileTime = null,
        int? codigoDePagina = null, params string[] anexos)
    {
        using var raiz = RootStorage.Create(arq, OpenMcdf.Version.V3);
        foreach (var (nome, bytes) in streams)
        {
            using var fluxo = raiz.CreateStream(nome);
            fluxo.Write(bytes);
        }

        var fixas = new List<byte>(new byte[32]);
        void Fixa(uint tag, long valor)
        {
            fixas.AddRange(BitConverter.GetBytes(tag));
            fixas.AddRange(BitConverter.GetBytes(6u));
            fixas.AddRange(BitConverter.GetBytes(valor));
        }
        if (dataFileTime is { } data)
            Fixa(0x00390040, data);
        if (codigoDePagina is { } codigo)
            Fixa(0x3FDE0003, codigo);
        using (var propriedades = raiz.CreateStream("__properties_version1.0"))
            propriedades.Write(fixas.ToArray());

        for (var i = 0; i < anexos.Length; i++)
        {
            var anexo = raiz.CreateStorage($"__attach_version1.0_#{i:X8}");
            using var nome = anexo.CreateStream("__substg1.0_3707001F");
            nome.Write(Encoding.Unicode.GetBytes(anexos[i]));
        }
    }

    private static byte[] U(string texto) => Encoding.Unicode.GetBytes(texto);

    [Fact]
    public async Task Msg_cabecalhos_corpo_e_anexos()
    {
        var arq = Caminho("reunião.msg");
        var data = new DateTime(2026, 12, 22, 14, 30, 0, DateTimeKind.Utc);
        CriarMsg(arq, new()
        {
            ["__substg1.0_0037001F"] = U("Reunião de planejamento"),
            ["__substg1.0_0C1A001F"] = U("Ana Souza"),
            ["__substg1.0_5D01001F"] = U("ana@exemplo.com"),
            ["__substg1.0_0E04001F"] = U("Bruno Lima"),
            ["__substg1.0_0E03001F"] = U("Carla Dias"),
            ["__substg1.0_1000001F"] = U("Olá, equipe.\r\nA reunião será às 15h."),
        }, data.ToFileTimeUtc(), anexos: ["pauta.pdf", "orçamento.xlsx"]);

        var md = await Md(arq);

        Assert.StartsWith("# Reunião de planejamento", md);
        Assert.Contains("| De | Ana Souza \\<ana@exemplo.com> |", md);
        Assert.Contains("| Para | Bruno Lima |", md);
        Assert.Contains("| Cc | Carla Dias |", md);
        Assert.Contains("| Data | " + data.ToLocalTime().ToString("yyyy-MM-dd HH:mm") + " |", md);
        Assert.Contains("Olá, equipe.\nA reunião será às 15h.", md);
        Assert.Contains("## Anexos\n\n- pauta.pdf\n- orçamento.xlsx", md);
    }

    [Fact]
    public async Task Msg_so_com_corpo_html_e_texto_ansi_na_code_page_da_mensagem()
    {
        var arq = Caminho("antigo.msg");
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        var latin1 = Encoding.GetEncoding(1252);
        CriarMsg(arq, new()
        {
            ["__substg1.0_0037001E"] = latin1.GetBytes("Promoção de verão"),
            ["__substg1.0_10130102"] = latin1.GetBytes("<html><body><h2>Ofertas</h2><p>Até <b>50%</b> de desconto.</p><script>alert(1)</script></body></html>"),
        }, codigoDePagina: 1252);

        var md = await Md(arq);

        Assert.StartsWith("# Promoção de verão", md);
        Assert.Contains("## Ofertas", md);
        Assert.Contains("Até **50%** de desconto.", md);
        Assert.DoesNotContain("alert", md);
    }

    [Fact]
    public async Task Msg_que_nao_e_do_outlook_tem_mensagem_clara()
    {
        var naoOle = Caminho("texto.msg");
        await File.WriteAllTextAsync(naoOle, "não sou um e-mail");
        var oleSemPropriedades = Caminho("vazio.msg");
        using (var raiz = RootStorage.Create(oleSemPropriedades, OpenMcdf.Version.V3))
        using (var fluxo = raiz.CreateStream("qualquer"))
            fluxo.Write([1, 2, 3]);

        Assert.Contains("e-mail do Outlook", (await Assert.ThrowsAsync<ConversaoException>(() => Md(naoOle))).Message);
        Assert.Contains("e-mail do Outlook", (await Assert.ThrowsAsync<ConversaoException>(() => Md(oleSemPropriedades))).Message);
    }

    // ---------- Excel antigo (.xls) ----------

    [Fact]
    public async Task Xls_abas_numeros_datas_e_barra_escapada()
    {
        var md = await Md(Exemplo("planilha-antiga.xls"));

        Assert.Contains("## Vendas\n\n| Região | Total | Data |", md);
        Assert.Contains("| Sul | 1234.5 | 2026-12-22 |", md);
        Assert.Contains("| Nordeste \\| Norte | 42 | 2027-01-05 |", md);
        Assert.Contains("## Notas\n\n| Observação |\n| --- |\n| Ação concluída |", md);
    }

    [Fact]
    public async Task Xls_com_senha_tem_mensagem_propria()
    {
        var erro = await Assert.ThrowsAsync<ConversaoException>(() => Md(Exemplo("planilha-com-senha.xls")));
        Assert.Equal("a planilha está protegida por senha.", erro.Message);
    }

    [Fact]
    public async Task Xlsx_renomeado_para_xls_tambem_converte()
    {
        var arq = Caminho("renomeado.xls");
        using (var doc = SpreadsheetDocument.Create(arq, SpreadsheetDocumentType.Workbook))
        {
            var livro = doc.AddWorkbookPart();
            livro.Workbook = new S.Workbook();
            var folha = livro.AddNewPart<WorksheetPart>();
            folha.Worksheet = new S.Worksheet(new S.SheetData(
                new S.Row(new S.Cell { CellReference = "A1", DataType = S.CellValues.InlineString, InlineString = new S.InlineString(new S.Text("Produto")) }),
                new S.Row(new S.Cell { CellReference = "A2", DataType = S.CellValues.InlineString, InlineString = new S.InlineString(new S.Text("Caderno")) })));
            livro.Workbook.AppendChild(new S.Sheets(new S.Sheet { Id = livro.GetIdOfPart(folha), SheetId = 1, Name = "Estoque" }));
        }

        Assert.Contains("## Estoque\n\n| Produto |\n| --- |\n| Caderno |", await Md(arq));
    }

    [Fact]
    public async Task Xlsx_que_e_xls_por_dentro_explica_que_basta_renomear()
    {
        var arq = Caminho("trocado.xlsx");
        File.Copy(Exemplo("planilha-antiga.xls"), arq);

        var erro = await Assert.ThrowsAsync<ConversaoException>(() => Md(arq));
        Assert.Contains("renomeie para .xls", erro.Message);
    }

    [Fact]
    public void Formatos_novos_entram_na_lista_de_extensoes()
    {
        foreach (var extensao in new[] { ".ipynb", ".epub", ".zip", ".msg", ".xls" })
            Assert.Contains(extensao, Conversor.Extensoes);
        Assert.False(Conversor.Suportado("antigo.doc"));
    }
}
