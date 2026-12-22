using System.Drawing;
using System.Drawing.Imaging;
using System.IO.Compression;
using System.Text;
using ConversorRapido.Core;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.Fonts.Standard14Fonts;
using UglyToad.PdfPig.Writer;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using S = DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace ConversorRapido.Tests;

public sealed class TestesConversores : IDisposable
{
    private readonly string _pasta = Directory.CreateTempSubdirectory("conversor-rapido-").FullName;

    public void Dispose() => Directory.Delete(_pasta, recursive: true);

    private string Caminho(string nome) => Path.Combine(_pasta, nome);

    private static Task<string> Md(string caminho) => Conversor.ParaMarkdownAsync(caminho);

    // ---------- Word ----------

    [Fact]
    public async Task Word_titulos_formatacao_links_listas_e_tabela()
    {
        var arq = Caminho("relatório.docx");
        using (var doc = WordprocessingDocument.Create(arq, WordprocessingDocumentType.Document))
        {
            var principal = doc.AddMainDocumentPart();
            // O id do estilo muda com o idioma do Word ("Ttulo1"); o nome interno é sempre "heading 1".
            principal.AddNewPart<StyleDefinitionsPart>().Styles = new W.Styles(
                new W.Style(new W.StyleName { Val = "heading 1" }) { Type = W.StyleValues.Paragraph, StyleId = "Ttulo1" });
            principal.AddNewPart<NumberingDefinitionsPart>().Numbering = new W.Numbering(
                new W.AbstractNum(new W.Level(new W.NumberingFormat { Val = W.NumberFormatValues.Bullet }) { LevelIndex = 0 })
                { AbstractNumberId = 1 },
                new W.AbstractNum(new W.Level(new W.NumberingFormat { Val = W.NumberFormatValues.Decimal }) { LevelIndex = 0 })
                { AbstractNumberId = 2 },
                new W.NumberingInstance(new W.AbstractNumId { Val = 1 }) { NumberID = 1 },
                new W.NumberingInstance(new W.AbstractNumId { Val = 2 }) { NumberID = 2 });
            var link = principal.AddHyperlinkRelationship(new Uri("https://example.com/"), true);

            W.Run R(string t, bool negrito = false, bool italico = false)
            {
                var run = new W.Run();
                if (negrito || italico)
                    run.Append(new W.RunProperties(negrito ? new W.Bold() : new W.Italic()));
                run.Append(new W.Text(t) { Space = SpaceProcessingModeValues.Preserve });
                return run;
            }

            W.Paragraph Item(int lista, string t) => new(
                new W.ParagraphProperties(new W.NumberingProperties(
                    new W.NumberingLevelReference { Val = 0 }, new W.NumberingId { Val = lista })),
                R(t));

            W.TableRow Linha(params string[] c) => new(c.Select(x => new W.TableCell(new W.Paragraph(R(x)))));

            principal.Document = new W.Document(new W.Body(
                new W.Paragraph(new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Ttulo1" }), R("Relatório", negrito: true)),
                new W.Paragraph(R("Texto "), R("forte", negrito: true), R(" e "), R("leve", italico: true)),
                new W.Paragraph(new W.Hyperlink(R("site")) { Id = link.Id }),
                Item(1, "maçã"),
                Item(2, "primeiro passo"),
                new W.Table(Linha("Nome", "Idade"), Linha("Ana", "30"))));
        }

        var md = await Md(arq);

        Assert.Contains("# Relatório\n", md);
        Assert.Contains("Texto **forte** e *leve*", md);
        Assert.Contains("[site](https://example.com/)", md);
        Assert.Contains("- maçã\n", md);
        Assert.Contains("1. primeiro passo\n", md);
        Assert.Contains("| Nome | Idade |\n| --- | --- |\n| Ana | 30 |", md);
    }

    [Fact]
    public async Task Word_corrompido_vira_mensagem_amigavel()
    {
        var arq = Caminho("quebrado.docx");
        await File.WriteAllTextAsync(arq, "isto não é um zip");
        var erro = await Assert.ThrowsAsync<ConversaoException>(() => Md(arq));
        Assert.Contains("corrompido", erro.Message);
    }

    // ---------- Excel ----------

    [Fact]
    public async Task Excel_textos_numeros_datas_booleanos_e_planilha_vazia()
    {
        var arq = Caminho("vendas.xlsx");
        using (var doc = SpreadsheetDocument.Create(arq, SpreadsheetDocumentType.Workbook))
        {
            var livro = doc.AddWorkbookPart();
            livro.Workbook = new S.Workbook();
            livro.AddNewPart<SharedStringTablePart>().SharedStringTable = new S.SharedStringTable(
                new S.SharedStringItem(new S.Text("Produto")),
                new S.SharedStringItem(new S.Text("Preço")),
                new S.SharedStringItem(new S.Text("Café | forte")));
            livro.AddNewPart<WorkbookStylesPart>().Stylesheet = new S.Stylesheet(new S.CellFormats(
                new S.CellFormat { NumberFormatId = 0 },
                new S.CellFormat { NumberFormatId = 14, ApplyNumberFormat = true }));

            S.Cell Comp(string r, int i) => new(new S.CellValue(i.ToString())) { CellReference = r, DataType = S.CellValues.SharedString };
            S.Cell Num(string r, string v, uint estilo = 0) => new(new S.CellValue(v)) { CellReference = r, StyleIndex = estilo };

            var dados = livro.AddNewPart<WorksheetPart>();
            dados.Worksheet = new S.Worksheet(new S.SheetData(
                new S.Row(Comp("A1", 0), Comp("B1", 1),
                    new S.Cell(new S.InlineString(new S.Text("Data"))) { CellReference = "C1", DataType = S.CellValues.InlineString })
                { RowIndex = 1 },
                new S.Row(Comp("A2", 2), Num("B2", "12.5"), Num("C2", "45658", estilo: 1),
                    new S.Cell(new S.CellValue("1")) { CellReference = "D2", DataType = S.CellValues.Boolean })
                { RowIndex = 2 },
                new S.Row(Num("C3", "3")) { RowIndex = 3 }));
            var vazia = livro.AddNewPart<WorksheetPart>();
            vazia.Worksheet = new S.Worksheet(new S.SheetData());

            livro.Workbook.AppendChild(new S.Sheets(
                new S.Sheet { Name = "Vendas", SheetId = 1, Id = livro.GetIdOfPart(dados) },
                new S.Sheet { Name = "Vazia", SheetId = 2, Id = livro.GetIdOfPart(vazia) }));
        }

        var md = await Md(arq);

        Assert.Contains("## Vendas\n", md);
        Assert.Contains("| Produto | Preço | Data |  |", md);
        Assert.Contains("| Café \\| forte | 12.5 | 2025-01-01 | TRUE |", md);
        Assert.Contains("|  |  | 3 |  |", md);
        Assert.Contains("## Vazia\n\n*(planilha vazia)*", md);
    }

    [Theory]
    [InlineData("A1", 0)]
    [InlineData("Z9", 25)]
    [InlineData("AA3", 26)]
    [InlineData("XFD1", 16_383)]
    [InlineData("ZZZZZZZZ1", 16_383)]
    public void Excel_indice_da_coluna(string referencia, int esperado) =>
        Assert.Equal(esperado, Excel.IndiceDaColuna(referencia));

    [Theory]
    [InlineData("dd/mm/yyyy", true)]
    [InlineData("h:mm", true)]
    [InlineData("#,##0.00", false)]
    [InlineData("\"dias\" 0", false)]
    [InlineData("[Red]0.00", false)]
    [InlineData("General", false)]
    public void Excel_formato_parece_data(string codigo, bool esperado) =>
        Assert.Equal(esperado, Excel.PareceData(codigo));

    // ---------- PowerPoint ----------

    [Fact]
    public async Task PowerPoint_titulo_texto_e_notas()
    {
        var arq = Caminho("aula.pptx");
        using (var doc = PresentationDocument.Create(arq, PresentationDocumentType.Presentation))
        {
            var apresentacao = doc.AddPresentationPart();
            var slide = apresentacao.AddNewPart<SlidePart>();
            slide.Slide = new P.Slide(new P.CommonSlideData(new P.ShapeTree(
                Forma(1, P.PlaceholderValues.Title, "Título do slide"),
                Forma(2, null, "Primeiro ponto", "Segundo ponto"))));
            slide.AddNewPart<NotesSlidePart>().NotesSlide = new P.NotesSlide(new P.CommonSlideData(new P.ShapeTree(
                Forma(3, P.PlaceholderValues.Body, "Lembrar de sorrir"))));
            apresentacao.Presentation = new P.Presentation(new P.SlideIdList(
                new P.SlideId { Id = 256, RelationshipId = apresentacao.GetIdOfPart(slide) }));
        }

        var md = await Md(arq);

        Assert.Contains("<!-- Slide 1 -->\n# Título do slide\n", md);
        Assert.Contains("Primeiro ponto\nSegundo ponto", md);
        Assert.Contains("### Notas:\nLembrar de sorrir", md);
    }

    private static P.Shape Forma(uint id, P.PlaceholderValues? tipo, params string[] paragrafos)
    {
        var app = new P.ApplicationNonVisualDrawingProperties();
        if (tipo is { } t)
            app.Append(new P.PlaceholderShape { Type = t });
        var corpo = new P.TextBody(new A.BodyProperties());
        foreach (var p in paragrafos)
            corpo.Append(new A.Paragraph(new A.Run(new A.Text(p))));
        return new P.Shape(
            new P.NonVisualShapeProperties(
                new P.NonVisualDrawingProperties { Id = id, Name = $"forma {id}" },
                new P.NonVisualShapeDrawingProperties(),
                app),
            new P.ShapeProperties(),
            corpo);
    }

    // ---------- PDF ----------

    [Fact]
    public async Task Pdf_com_texto()
    {
        var arq = Caminho("documento.pdf");
        var construtor = new PdfDocumentBuilder();
        var fonte = construtor.AddStandard14Font(Standard14Font.Helvetica);
        construtor.AddPage(PageSize.A4).AddText("Ola mundo PDF", 12, new PdfPoint(25, 700), fonte);
        await File.WriteAllBytesAsync(arq, construtor.Build());

        Assert.Contains("Ola mundo PDF", await Md(arq));
    }

    [Fact]
    public async Task Pdf_em_branco_explica_que_nem_o_ocr_achou_texto()
    {
        var arq = Caminho("em-branco.pdf");
        var construtor = new PdfDocumentBuilder();
        construtor.AddPage(PageSize.A4);
        await File.WriteAllBytesAsync(arq, construtor.Build());

        var erro = await Assert.ThrowsAsync<ConversaoException>(() => Md(arq));
        Assert.Contains("OCR não encontrou texto", erro.Message);
    }

    /// <summary>PNG com uma linha de texto grande, como uma folha digitalizada.</summary>
    private static byte[] ImagemComTexto(string texto)
    {
        using var bmp = new Bitmap(1600, 300);
        using (var g = Graphics.FromImage(bmp))
        using (var fonte = new Font("Arial", 60, FontStyle.Bold))
        {
            g.Clear(Color.White);
            g.DrawString(texto, fonte, Brushes.Black, 30, 90);
        }
        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        return ms.ToArray();
    }

    [Fact]
    public async Task Pdf_digitalizado_passa_pelo_ocr()
    {
        var arq = Caminho("digitalizado.pdf");
        var construtor = new PdfDocumentBuilder();
        construtor.AddPage(PageSize.A4)
            .AddPng(ImagemComTexto("CONVERSOR RAPIDO 2026"), new PdfRectangle(20, 600, 575, 704));
        await File.WriteAllBytesAsync(arq, construtor.Build());

        var md = await Md(arq);

        Assert.StartsWith("## Página 1\n", md);
        Assert.Contains("CONVERSOR", md);
    }

    [Fact]
    public async Task Pdf_digitalizado_com_numero_de_pagina_selecionavel_passa_pelo_ocr()
    {
        var arq = Caminho("com-numero.pdf");
        var construtor = new PdfDocumentBuilder();
        var fonte = construtor.AddStandard14Font(Standard14Font.Helvetica);
        var pagina = construtor.AddPage(PageSize.A4);
        pagina.AddPng(ImagemComTexto("CONVERSOR RAPIDO 2026"), new PdfRectangle(20, 600, 575, 704));
        pagina.AddText("12", 10, new PdfPoint(290, 30), fonte);
        await File.WriteAllBytesAsync(arq, construtor.Build());

        Assert.Contains("CONVERSOR", await Md(arq));
    }

    [Fact]
    public void Numeros_nas_mensagens_saem_no_formato_brasileiro_em_qualquer_idioma_do_windows()
    {
        var original = System.Globalization.CultureInfo.CurrentCulture;
        try
        {
            System.Globalization.CultureInfo.CurrentCulture = System.Globalization.CultureInfo.GetCultureInfo("en-US");
            Assert.Equal("3.000.000", Numeros.Milhares(3_000_000));
        }
        finally
        {
            System.Globalization.CultureInfo.CurrentCulture = original;
        }
    }

    [Fact]
    public async Task Pagina_curta_de_verdade_nao_some_quando_o_ocr_nao_acha_nada()
    {
        var arq = Caminho("curta.pdf");
        var construtor = new PdfDocumentBuilder();
        var fonte = construtor.AddStandard14Font(Standard14Font.Helvetica);
        construtor.AddPage(PageSize.A4).AddText("Fim", 1, new PdfPoint(25, 700), fonte); // pequeno demais para o OCR em qualquer idioma
        await File.WriteAllBytesAsync(arq, construtor.Build());

        Assert.Contains("Fim", await Md(arq));
    }

    [Fact]
    public void Ocr_junta_linhas_na_mesma_altura()
    {
        var caixas = new Ocr.Caixa[]
        {
            new(100, 100, 900, 130, "Questão 1 – Base e coordenadas"), new(1400, 98, 1600, 128, "2,0 pontos"),
            new(700, 200, 720, 225, "2"), new(600, 202, 620, 227, "1"), // linha de uma matriz, fora de ordem
            new(600, 240, 620, 265, "3"), new(700, 238, 720, 263, "6"),
        };
        Assert.Equal(
            ["Questão 1 – Base e coordenadas 2,0 pontos", "1 2", "3 6"],
            Ocr.JuntarNaMesmaAltura(caixas, 1700));
    }

    [Fact]
    public void Ocr_nao_mistura_duas_colunas_de_texto()
    {
        var caixas = new Ocr.Caixa[]
        {
            new(50, 100, 800, 130, "fim da frase da coluna esquerda"),
            new(900, 102, 1650, 132, "começo da frase da coluna direita"),
        };
        Assert.Equal(
            ["fim da frase da coluna esquerda", "começo da frase da coluna direita"],
            Ocr.JuntarNaMesmaAltura(caixas, 1700));
    }

    [Fact]
    public void Ocr_colchete_alto_nao_junta_as_linhas_da_matriz()
    {
        var caixas = new Ocr.Caixa[]
        {
            new(580, 190, 595, 280, "["), // colchete que cobre as 2 linhas
            new(600, 200, 620, 225, "1"), new(700, 200, 720, 225, "2"),
            new(600, 240, 620, 265, "3"), new(700, 240, 720, 265, "6"),
        };
        var linhas = Ocr.JuntarNaMesmaAltura(caixas, 1700);
        Assert.Contains("1 2", linhas);
        Assert.Contains("3 6", linhas);
    }

    [Fact]
    public void Ocr_fim_de_paragrafo_nao_se_junta_com_a_outra_coluna()
    {
        var caixas = new Ocr.Caixa[]
        {
            new(50, 60, 800, 90, "linha inteira da coluna esquerda"),
            new(900, 60, 1650, 90, "linha inteira da coluna direita"),
            new(50, 100, 250, 130, "do tema."), // fim curto do parágrafo
            new(900, 102, 1650, 132, "outra frase da coluna direita"),
        };
        Assert.Equal(
            ["linha inteira da coluna esquerda", "linha inteira da coluna direita", "do tema.", "outra frase da coluna direita"],
            Ocr.JuntarNaMesmaAltura(caixas, 1700));
    }

    [Fact]
    public void Ocr_tres_colunas_estreitas_nao_se_misturam()
    {
        var caixas = new List<Ocr.Caixa>();
        var esperado = new List<string>();
        for (var linha = 0; linha < 3; linha++)
            for (var col = 0; col < 3; col++)
            {
                double x = 50 + 550 * col, y = 100 + 40 * linha;
                caixas.Add(new(x, y, x + 450, y + 30, $"c{col}l{linha}")); // 450 px < 30% de 1700
                esperado.Add($"c{col}l{linha}");
            }
        Assert.Equal(esperado, Ocr.JuntarNaMesmaAltura(caixas, 1700));
    }

    [Fact]
    public void Ocr_caixa_sem_altura_fica_sozinha()
    {
        var caixas = new Ocr.Caixa[] { new(100, 100, 300, 130, "título"), new(400, 110, 500, 110, "_") };
        Assert.Equal(["título", "_"], Ocr.JuntarNaMesmaAltura(caixas, 1700));
    }

    [Fact]
    public async Task Pdf_misto_mantem_texto_e_le_a_pagina_digitalizada()
    {
        var arq = Caminho("misto.pdf");
        var construtor = new PdfDocumentBuilder();
        var fonte = construtor.AddStandard14Font(Standard14Font.Helvetica);
        construtor.AddPage(PageSize.A4).AddText("Pagina digitada", 12, new PdfPoint(25, 700), fonte);
        construtor.AddPage(PageSize.A4)
            .AddPng(ImagemComTexto("CONVERSOR RAPIDO 2026"), new PdfRectangle(20, 600, 575, 704));
        await File.WriteAllBytesAsync(arq, construtor.Build());

        var md = await Md(arq);

        Assert.Contains("## Página 1\n\nPagina digitada", md);
        Assert.Contains("## Página 2", md);
        Assert.Contains("CONVERSOR", md[md.IndexOf("## Página 2", StringComparison.Ordinal)..]);
    }

    // ---------- HTML, CSV, JSON, texto ----------

    [Fact]
    public async Task Html_sem_scripts_com_titulos_e_links()
    {
        var arq = Caminho("pagina.html");
        await File.WriteAllTextAsync(arq,
            "<html><head><style>p{color:red}</style><script>alert('x')</script></head>" +
            "<body><h1>Olá</h1><p>Veja o <a href=\"https://example.com\">site</a>.</p></body></html>");

        var md = await Md(arq);

        Assert.Contains("# Olá", md);
        Assert.Contains("[site](https://example.com)", md);
        Assert.DoesNotContain("alert", md);
        Assert.DoesNotContain("color:red", md);
    }

    [Fact]
    public async Task Csv_com_ponto_e_virgula_aspas_e_barra_vertical()
    {
        var arq = Caminho("tabela.csv");
        await File.WriteAllTextAsync(arq, "nome;obs\r\nAna;\"disse \"\"oi\"\"; tchau\"\r\nBia;a|b\r\n\r\n");

        var md = await Md(arq);

        Assert.Equal("| nome | obs |\n| --- | --- |\n| Ana | disse \"oi\"; tchau |\n| Bia | a\\|b |\n", md);
    }

    [Fact]
    public async Task Json_formatado_em_bloco_de_codigo()
    {
        var arq = Caminho("dados.json");
        await File.WriteAllTextAsync(arq, "{\"nome\":\"João\",\"itens\":[1,2]}");

        var md = await Md(arq);

        Assert.StartsWith("```json\n{\n  \"nome\": \"João\",", md);
        Assert.EndsWith("}\n```\n", md);
    }

    [Fact]
    public async Task Json_invalido_aparece_como_esta()
    {
        var arq = Caminho("ruim.json");
        await File.WriteAllTextAsync(arq, "{ isto não é json");
        Assert.Equal("```json\n{ isto não é json\n```\n", await Md(arq));
    }

    [Fact]
    public async Task Texto_em_windows_1252_e_lido_com_acentos()
    {
        var arq = Caminho("antigo.txt");
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        await File.WriteAllBytesAsync(arq, Encoding.GetEncoding(1252).GetBytes("ação e coração"));
        Assert.Equal("ação e coração\n", await Md(arq));
    }

    [Fact]
    public async Task Binario_renomeado_para_txt_e_recusado()
    {
        var arq = Caminho("falso.txt");
        await File.WriteAllBytesAsync(arq, [0x50, 0x4B, 0x03, 0x04, 0x00, 0x00, 0x01, 0x02]);
        var erro = await Assert.ThrowsAsync<ConversaoException>(() => Md(arq));
        Assert.Contains("não é texto", erro.Message);
    }

    // ---------- Imagem (OCR do Windows) ----------

    [Fact]
    public async Task Imagem_com_texto_passa_pelo_ocr()
    {
        var arq = Caminho("print.png");
        using (var bmp = new Bitmap(1000, 220))
        using (var g = Graphics.FromImage(bmp))
        using (var fonte = new Font("Arial", 48, FontStyle.Bold))
        {
            g.Clear(Color.White);
            g.DrawString("CONVERSOR RAPIDO 2026", fonte, Brushes.Black, 20, 60);
            bmp.Save(arq, ImageFormat.Png);
        }

        var md = await Md(arq);

        Assert.StartsWith("# print\n", md);
        Assert.Contains("CONVERSOR", md);
    }

    [Fact]
    public async Task Ocr_respeita_cancelamento()
    {
        var arq = Caminho("cancelar.png");
        using (var bmp = new Bitmap(50, 50))
            bmp.Save(arq, ImageFormat.Png);
        using var cts = new CancellationTokenSource();
        cts.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Conversor.ConverterAsync(arq, null, cts.Token));
    }

    // ---------- Gravação e regras gerais ----------

    [Fact]
    public async Task Nunca_sobrescreve_e_nao_deixa_temporario()
    {
        var arq = Caminho("ação.txt");
        await File.WriteAllTextAsync(arq, "olá");

        var r1 = await Conversor.ConverterAsync(arq, null);
        var r2 = await Conversor.ConverterAsync(arq, null);
        var r3 = await Conversor.ConverterAsync(arq, null);

        Assert.True(r1.Ok && r2.Ok && r3.Ok);
        Assert.Equal(Caminho("ação.md"), r1.Destino);
        Assert.Equal(Caminho("ação (txt).md"), r2.Destino);
        Assert.Equal(Caminho("ação (txt 2).md"), r3.Destino);
        Assert.Equal("olá\n", await File.ReadAllTextAsync(r1.Destino!));
        Assert.Empty(Directory.GetFiles(_pasta, "*.tmp"));
    }

    [Fact]
    public async Task Grava_na_pasta_escolhida_criando_se_preciso()
    {
        var arq = Caminho("nota.txt");
        await File.WriteAllTextAsync(arq, "oi");
        var saida = Caminho(Path.Combine("saida", "sub"));

        var r = await Conversor.ConverterAsync(arq, saida);

        Assert.Equal(Path.Combine(saida, "nota.md"), r.Destino);
    }

    [Fact]
    public async Task Formato_nao_suportado_e_arquivo_sumido_viram_erro_no_resultado()
    {
        var mp3 = Caminho("musica.mp3");
        await File.WriteAllBytesAsync(mp3, [1, 2, 3]);

        var r1 = await Conversor.ConverterAsync(mp3, null);
        var r2 = await Conversor.ConverterAsync(Caminho("nao-existe.docx"), null);

        Assert.Contains("ainda não é suportado", r1.Erro);
        Assert.Contains("não existe", r2.Erro);
    }

    [Fact]
    public async Task Arquivo_acima_do_limite_e_recusado_sem_ler()
    {
        var arq = Caminho("enorme.txt");
        using (var f = File.Create(arq))
            f.SetLength(Conversor.LimiteArquivo + 1);

        var r = await Conversor.ConverterAsync(arq, null);

        Assert.Contains("limite de 300 MB", r.Erro);
    }

    [Fact]
    public void Normalizar_limpa_espacos_e_linhas_vazias()
    {
        Assert.Equal("a\n\nb\n", Conversor.Normalizar("\r\n\na  \r\n\r\n\r\n\r\nb\n\n"));
        Assert.Equal("", Conversor.Normalizar("\n\n"));
    }

    // ---------- Arquivos hostis (achados da revisão e dos testes de QA) ----------

    private const string NsWord = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private string CriarZip(string nome, params (string Caminho, string Conteudo)[] partes)
    {
        var arq = Caminho(nome);
        using var zip = System.IO.Compression.ZipFile.Open(arq, System.IO.Compression.ZipArchiveMode.Create);
        foreach (var (caminho, conteudo) in partes)
        {
            using var escritor = new StreamWriter(zip.CreateEntry(caminho).Open());
            escritor.Write(conteudo);
        }
        return arq;
    }

    [Fact]
    public async Task Docx_com_aninhamento_absurdo_e_recusado_sem_derrubar_o_processo()
    {
        // Antes: 50.000 <w:sdt> aninhados derrubavam o processo com StackOverflow (impossível de capturar).
        const int niveis = 5_000;
        var corpo = new StringBuilder($"<w:document xmlns:w=\"{NsWord}\"><w:body>");
        corpo.Insert(corpo.Length, "<w:sdt><w:sdtContent>", niveis);
        corpo.Insert(corpo.Length, "</w:sdtContent></w:sdt>", niveis);
        corpo.Append("</w:body></w:document>");
        var arq = CriarZip("fundo.docx", ("word/document.xml", corpo.ToString()));

        var erro = await Assert.ThrowsAsync<ConversaoException>(() => Md(arq));

        Assert.Contains("profunda demais", erro.Message);
    }

    [Fact]
    public void Zip_bomb_e_recusada_pelo_tamanho_descompactado()
    {
        var arq = CriarZip("bomba.docx", ("word/document.xml", $"<a>{new string(' ', 2_000_000)}</a>"));

        var erro = Assert.Throws<ConversaoException>(
            () => Pacote.Validar(arq, CancellationToken.None, limite: Conversor.Megabyte));

        Assert.Contains("zip bomb", erro.Message);
    }

    [Fact]
    public async Task Office_protegido_por_senha_tem_mensagem_propria()
    {
        var arq = Caminho("secreto.docx");
        await File.WriteAllBytesAsync(arq, [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 0, 0, 0]);

        var erro = await Assert.ThrowsAsync<ConversaoException>(() => Md(arq));

        Assert.Contains("protegido por senha", erro.Message);
    }

    [Fact]
    public async Task Word_escapa_markdown_e_descarta_links_perigosos()
    {
        var arq = Caminho("escape.docx");
        using (var doc = WordprocessingDocument.Create(arq, WordprocessingDocumentType.Document))
        {
            var principal = doc.AddMainDocumentPart();
            var perigoso = principal.AddHyperlinkRelationship(new Uri("javascript:alert(1)"), true);
            principal.Document = new W.Document(new W.Body(
                new W.Paragraph(new W.Run(new W.Text("# 2*3*4 e _x_ [a]"))),
                new W.Paragraph(new W.Hyperlink(new W.Run(new W.Text("clique"))) { Id = perigoso.Id })));
        }

        var md = await Md(arq);

        Assert.Contains(@"\# 2\*3\*4 e \_x\_ \[a\]", md);
        Assert.Contains("clique", md);
        Assert.DoesNotContain("javascript", md);
    }

    [Fact]
    public async Task Excel_calendario_1904_e_celulas_fora_de_ordem()
    {
        var arq = Caminho("mac.xlsx");
        using (var doc = SpreadsheetDocument.Create(arq, SpreadsheetDocumentType.Workbook))
        {
            var livro = doc.AddWorkbookPart();
            livro.Workbook = new S.Workbook(new S.WorkbookProperties { Date1904 = true });
            livro.AddNewPart<WorkbookStylesPart>().Stylesheet = new S.Stylesheet(new S.CellFormats(
                new S.CellFormat { NumberFormatId = 0 },
                new S.CellFormat { NumberFormatId = 14, ApplyNumberFormat = true }));
            S.Cell Texto(string r, string v) => new(new S.InlineString(new S.Text(v))) { CellReference = r, DataType = S.CellValues.InlineString };
            var dados = livro.AddNewPart<WorksheetPart>();
            dados.Worksheet = new S.Worksheet(new S.SheetData(
                new S.Row(Texto("C1", "c"), Texto("A1", "a")) { RowIndex = 1 },
                new S.Row(new S.Cell(new S.CellValue("1")) { CellReference = "A2", StyleIndex = 1 }) { RowIndex = 2 }));
            livro.Workbook.AppendChild(new S.Sheets(new S.Sheet { Name = "Mac", SheetId = 1, Id = livro.GetIdOfPart(dados) }));
        }

        var md = await Md(arq);

        Assert.Contains("| a |  | c |", md);
        Assert.Contains("| 1904-01-02 |", md);
    }

    [Fact]
    public async Task Texto_utf16_sem_bom_e_lido()
    {
        var arq = Caminho("utf16.txt");
        await File.WriteAllBytesAsync(arq, Encoding.Unicode.GetBytes("Relatório de ação"));
        Assert.Equal("Relatório de ação\n", await Md(arq));
    }

    [Fact]
    public async Task Html_com_aninhamento_absurdo_e_recusado_e_script_sem_fechar_some()
    {
        var fundo = Caminho("fundo.html");
        await File.WriteAllTextAsync(fundo, string.Concat(Enumerable.Repeat("<ul><li>", Html.ProfundidadeMaxima + 10)) + "x");
        var script = Caminho("script.html");
        await File.WriteAllTextAsync(script, "<p>Olá</p><script>var segredo = 1;");

        var erro = await Assert.ThrowsAsync<ConversaoException>(() => Md(fundo));
        var md = await Md(script);

        Assert.Contains("profunda demais", erro.Message);
        Assert.Contains("Olá", md);
        Assert.DoesNotContain("segredo", md);
    }

    [Fact]
    public async Task Pacote_vazio_e_documento_sem_texto_dao_erro_claro()
    {
        var vazio = CriarZip("vazio.docx");
        var semTexto = Caminho("sem-texto.docx");
        using (var doc = WordprocessingDocument.Create(semTexto, WordprocessingDocumentType.Document))
            doc.AddMainDocumentPart().Document = new W.Document(new W.Body(new W.Paragraph()));

        var e1 = await Assert.ThrowsAsync<ConversaoException>(() => Md(vazio));
        var e2 = await Assert.ThrowsAsync<ConversaoException>(() => Md(semTexto));

        Assert.Contains("sem conteúdo", e1.Message);
        Assert.Contains("não há texto", e2.Message);
    }

    [Fact]
    public async Task Cancelamento_interrompe_conversao_sincrona()
    {
        var arq = Caminho("longo.csv");
        await File.WriteAllTextAsync(arq, "a;b\n1;2\n");
        using var cts = new CancellationTokenSource();
        cts.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Conversor.ParaMarkdownAsync(arq, cts.Token));
    }

    [Fact]
    public async Task Texto_acima_de_50_MB_e_recusado()
    {
        var arq = Caminho("grande.csv");
        using (var f = File.Create(arq))
            f.SetLength(Conversor.LimiteTexto + 1);

        var r = await Conversor.ConverterAsync(arq, null);

        Assert.Contains("arquivos de texto passam do limite de 50 MB", r.Erro);
    }

    [Fact]
    public async Task Pasta_e_arquivo_sem_extensao_tem_mensagens_proprias()
    {
        var semExtensao = Caminho("LEIAME");
        await File.WriteAllTextAsync(semExtensao, "oi");

        var r1 = await Conversor.ConverterAsync(_pasta, null);
        var r2 = await Conversor.ConverterAsync(semExtensao, null);

        Assert.Contains("é uma pasta", r1.Erro);
        Assert.Contains("sem extensão", r2.Erro);
    }

    [Fact]
    public async Task Planilha_grande_legitima_nao_e_confundida_com_ataque()
    {
        // Regressão da rodada 2: 300 mil linhas x 6 colunas eram recusadas pelo limite de elementos.
        const int linhas = 250_000;
        var arq = Caminho("grande.xlsx");
        using (var doc = SpreadsheetDocument.Create(arq, SpreadsheetDocumentType.Workbook))
        {
            var livro = doc.AddWorkbookPart();
            livro.Workbook = new S.Workbook();
            var parte = livro.AddNewPart<WorksheetPart>();
            using (var escritor = OpenXmlWriter.Create(parte))
            {
                escritor.WriteStartElement(new S.Worksheet());
                escritor.WriteStartElement(new S.SheetData());
                for (var r = 1; r <= linhas; r++)
                {
                    escritor.WriteStartElement(new S.Row());
                    for (var c = 0; c < 6; c++)
                    {
                        escritor.WriteStartElement(new S.Cell { CellReference = $"{(char)('A' + c)}{r}" });
                        escritor.WriteElement(new S.CellValue((r * 10 + c).ToString()));
                        escritor.WriteEndElement();
                    }
                    escritor.WriteEndElement();
                }
                escritor.WriteEndElement();
                escritor.WriteEndElement();
            }
            livro.Workbook.AppendChild(new S.Sheets(new S.Sheet { Name = "Dados", SheetId = 1, Id = livro.GetIdOfPart(parte) }));
        }

        var md = await Md(arq);

        Assert.Contains($"| {linhas * 10} | {linhas * 10 + 1} |", md);
    }

    [Fact]
    public async Task Html_script_com_fechamento_de_outra_tag_nao_vaza()
    {
        var arq = Caminho("misturado.html");
        await File.WriteAllTextAsync(arq,
            "<p>Antes</p><script>document.write('<style>x</style>VAZOU')</script><!-- comentário --><p>Depois</p>");

        var md = await Md(arq);

        Assert.Contains("Antes", md);
        Assert.Contains("Depois", md);
        Assert.DoesNotContain("VAZOU", md);
        Assert.DoesNotContain("comentário", md);
    }

    [Theory]
    [InlineData("- não é lista", @"\- não é lista")]
    [InlineData("1. nem isto", @"1\. nem isto")]
    [InlineData("> nem citação", @"\> nem citação")]
    [InlineData("snake_case fica igual", "snake_case fica igual")]
    [InlineData("_ênfase_", @"\_ênfase\_")]
    [InlineData("ano 2026. ok", "ano 2026. ok")]
    public void Escape_de_markdown(string entrada, string esperado) =>
        Assert.Equal(esperado, ConversorRapido.Core.Md.Escapar(entrada));

    [Theory]
    [InlineData(@"..\fora")]
    [InlineData("sub/pasta")]
    [InlineData("")]
    public void Gravar_recusa_nome_que_sai_da_pasta(string nome) =>
        Assert.Throws<ArgumentException>(() => Conversor.GravarSemSobrescrever(nome, _pasta, "x", ".txt"));

    [Fact]
    public async Task Word_tabela_aninhada_nao_perde_conteudo()
    {
        var arq = Caminho("aninhada.docx");
        W.TableCell Celula(params OpenXmlElement[] filhos) => new(filhos);
        W.Paragraph P(string t) => new(new W.Run(new W.Text(t)));
        using (var doc = WordprocessingDocument.Create(arq, WordprocessingDocumentType.Document))
        {
            var interna = new W.Table(new W.TableRow(Celula(P("texto interno"))));
            doc.AddMainDocumentPart().Document = new W.Document(new W.Body(new W.Table(
                new W.TableRow(Celula(P("A")), Celula(P("B"))),
                new W.TableRow(Celula(P("antes"), interna, P("depois")), Celula(P("x"))))));
        }

        var md = await Md(arq);

        Assert.Contains("| antes texto interno depois | x |", md);
    }

    [Theory]
    [InlineData("A|B", "A\\|B")]       // texto cru: escapa
    [InlineData("A\\|B", "A\\|B")]     // já escapado (veio de Escapar): não escapa de novo
    [InlineData("A\\\\|B", "A\\\\\\|B")] // "\\" é barra literal: o "|" seguinte ainda precisa de escape
    public void Celula_nao_escapa_barra_vertical_duas_vezes(string entrada, string esperado) =>
        Assert.Equal(esperado, ConversorRapido.Core.Md.Celula(entrada));

    [Fact]
    public async Task Word_celula_com_barra_vertical_nao_quebra_tabela()
    {
        var arq = Caminho("barra.docx");
        W.TableCell C(string t) => new(new W.Paragraph(new W.Run(new W.Text(t))));
        using (var doc = WordprocessingDocument.Create(arq, WordprocessingDocumentType.Document))
            doc.AddMainDocumentPart().Document = new W.Document(new W.Body(new W.Table(
                new W.TableRow(C("H1"), C("H2")), new W.TableRow(C("A|B"), C("x")))));

        var md = await Md(arq);

        Assert.Contains("| A\\|B | x |", md);
    }

    [Fact]
    public void Planilha_com_linha_gigante_e_recusada_sem_gastar_memoria()
    {
        var arq = Caminho("linha_gigante.xlsx");
        using (var doc = SpreadsheetDocument.Create(arq, SpreadsheetDocumentType.Workbook))
        {
            var livro = doc.AddWorkbookPart();
            livro.Workbook = new S.Workbook();
            var folha = livro.AddNewPart<WorksheetPart>();
            using (var w = OpenXmlWriter.Create(folha))
            {
                w.WriteStartElement(new S.Worksheet());
                w.WriteStartElement(new S.SheetData());
                w.WriteStartElement(new S.Row());
                for (var i = 0; i < 60_000; i++) // 60 mil células x 2 elementos > 100 mil numa linha
                {
                    w.WriteStartElement(new S.Cell());
                    w.WriteElement(new S.CellValue("1"));
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndElement();
                w.WriteEndElement();
            }
            livro.Workbook.AppendChild(new S.Sheets(new S.Sheet { Id = livro.GetIdOfPart(folha), SheetId = 1, Name = "A" }));
        }

        var erro = Assert.Throws<ConversaoException>(() => Pacote.Validar(arq, CancellationToken.None));

        Assert.Contains("mais de 100.000 elementos", erro.Message);
    }

    [Fact]
    public void String_compartilhada_gigante_e_recusada()
    {
        var arq = Caminho("si_gigante.xlsx");
        using (var doc = SpreadsheetDocument.Create(arq, SpreadsheetDocumentType.Workbook))
        {
            var livro = doc.AddWorkbookPart();
            livro.Workbook = new S.Workbook();
            var strings = livro.AddNewPart<SharedStringTablePart>();
            using (var w = OpenXmlWriter.Create(strings))
            {
                w.WriteStartElement(new S.SharedStringTable());
                w.WriteStartElement(new S.SharedStringItem());
                for (var i = 0; i < 60_000; i++) // 60 mil runs x 2 elementos > 100 mil numa só <si>
                {
                    w.WriteStartElement(new S.Run());
                    w.WriteElement(new S.Text("x"));
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndElement();
            }
            var folha = livro.AddNewPart<WorksheetPart>();
            folha.Worksheet = new S.Worksheet(new S.SheetData(new S.Row(
                new S.Cell { CellReference = "A1", DataType = S.CellValues.SharedString, CellValue = new S.CellValue("0") })));
            livro.Workbook.AppendChild(new S.Sheets(new S.Sheet { Id = livro.GetIdOfPart(folha), SheetId = 1, Name = "A" }));
        }

        var erro = Assert.Throws<ConversaoException>(() => Pacote.Validar(arq, CancellationToken.None));

        Assert.Contains("mais de 100.000 elementos", erro.Message);
    }

    /// <summary>Pacote montado à mão: o caminho de cada parte é escolhido pelo "atacante".</summary>
    private static void CriarPacote(string arq, Dictionary<string, string> textos, (string Caminho, string Abre, string Item, string Fecha) parteGrande)
    {
        using var zip = ZipFile.Open(arq, ZipArchiveMode.Create);
        foreach (var (nome, texto) in textos)
        {
            using var w = new StreamWriter(zip.CreateEntry(nome).Open());
            w.Write(texto);
        }
        using var g = new StreamWriter(zip.CreateEntry(parteGrande.Caminho).Open());
        g.Write(parteGrande.Abre);
        for (var i = 0; i <= Pacote.ElementosMaximos; i++)
            g.Write(parteGrande.Item);
        g.Write(parteGrande.Fecha);
    }

    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    [Fact]
    public void Estilos_escondidos_na_pasta_das_planilhas_nao_escapam_do_teto()
    {
        var arq = Caminho("estilo_oculto.xlsx");
        CriarPacote(arq, new()
        {
            ["_rels/.rels"] = $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"r1\" Type=\"{Rel}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>",
            ["xl/_rels/workbook.xml.rels"] = $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"r1\" Type=\"{Rel}/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"r2\" Type=\"{Rel}/styles\" Target=\"/xl/worksheets/estilo.xml\"/></Relationships>",
            ["xl/workbook.xml"] = "<workbook/>",
            ["xl/worksheets/sheet1.xml"] = "<worksheet><sheetData/></worksheet>",
        }, ("xl/worksheets/estilo.xml", "<styleSheet><cellXfs>", "<xf/>", "</cellXfs></styleSheet>"));

        var erro = Assert.Throws<ConversaoException>(() => Pacote.Validar(arq, CancellationToken.None));

        Assert.Contains("3.000.000 elementos", erro.Message);
    }

    [Fact]
    public void Documento_do_word_na_pasta_das_planilhas_nao_escapa_do_teto()
    {
        var arq = Caminho("docx_oculto.docx");
        CriarPacote(arq, new()
        {
            ["_rels/.rels"] = $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"r1\" Type=\"{Rel}/officeDocument\" Target=\"xl/worksheets/d.xml\"/></Relationships>",
        }, ("xl/worksheets/d.xml", "<document><body>", "<p/>", "</body></document>"));

        var erro = Assert.Throws<ConversaoException>(() => Pacote.Validar(arq, CancellationToken.None));

        Assert.Contains("3.000.000 elementos", erro.Message);
    }

    [Theory]
    [InlineData("xl/", "worksheets/sheet1.xml", "xl/worksheets/sheet1.xml")]
    [InlineData("xl/", "/xl/sharedStrings.xml", "xl/sharedStrings.xml")]
    [InlineData("xl/", "../word/./document.xml", "word/document.xml")]
    [InlineData("", "xl/work%20book.xml", "xl/work book.xml")]
    public void Alvo_de_relacionamento_e_resolvido(string pasta, string alvo, string esperado) =>
        Assert.Equal(esperado, Pacote.ResolverAlvo(pasta, alvo));

    [Fact]
    public async Task Html_link_javascript_vira_texto_simples()
    {
        var arq = Caminho("js.html");
        await File.WriteAllTextAsync(arq,
            "<p><a href=\"JaVaScRiPt:alert(1)\">um</a> <a href='javascript:x()'>dois</a> <a href=\"https://ok.com\">três</a></p>");

        var md = await Md(arq);

        Assert.DoesNotContain("javascript", md, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("um", md);
        Assert.Contains("dois", md);
        Assert.Contains("[três](https://ok.com)", md);
    }

    [Theory]
    [InlineData("vazio.json")]
    [InlineData("vazio.xml")]
    public async Task Json_e_xml_vazios_dao_erro_de_sem_texto(string nome)
    {
        var arq = Caminho(nome);
        await File.WriteAllTextAsync(arq, "  \n");
        var erro = await Assert.ThrowsAsync<ConversaoException>(() => Md(arq));
        Assert.Contains("não há texto", erro.Message);
    }

    [Fact]
    public async Task Arquivo_aberto_em_outro_programa_tem_mensagem_em_portugues()
    {
        var arq = Caminho("travado.txt");
        await File.WriteAllTextAsync(arq, "oi");
        using var trava = new FileStream(arq, FileMode.Open, FileAccess.ReadWrite, FileShare.None);

        var r = await Conversor.ConverterAsync(arq, null);

        Assert.Contains("aberto em outro programa", r.Erro);
    }

    [Fact]
    public void Relatorio_tambem_nunca_e_sobrescrito()
    {
        var a = Conversor.GravarSemSobrescrever("relatorio", _pasta, "um", ".txt");
        var b = Conversor.GravarSemSobrescrever("relatorio", _pasta, "dois", ".txt");

        Assert.Equal(Caminho("relatorio.txt"), a);
        Assert.Equal(Caminho("relatorio (2).txt"), b);
        Assert.Equal("um", File.ReadAllText(a));
    }
}
