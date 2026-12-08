using System.IO.Compression;
using System.Text;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;
using System.Runtime.CompilerServices;
using FastReport;
using FastReport.Design;
using FastReport.DocxImport;
using FastReport.Export.Image;
using FastReport.Export.Pdf;
using FastReport.Table;
using Config = FastReport.Utils.Config;
using DocumentFormat.OpenXml.Packaging;
using W = DocumentFormat.OpenXml.Wordprocessing;

internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.ThrowException);
        if (Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
            throw new InvalidOperationException("The designer requires an STA thread.");
        var folder = Path.Combine(Path.GetTempPath(), "FastReport.DocxImport.Tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        Config.Folder = folder;
        try { Run(args); }
        finally
        {
            AppDomain.CurrentDomain.ProcessExit += (_, _) =>
            {
                if (Directory.Exists(folder)) Directory.Delete(folder, true);
            };
        }
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static void Run(string[] args)
    {
        Console.WriteLine("Designer thread apartment: STA");

        static void Check(bool condition, string message)
        {
            if (!condition) throw new Exception(message);
        }

        static bool IsGridMultiple(float value, float step)
        {
            if (float.IsNaN(value) || float.IsInfinity(value)) return false;
            var nearest = (float)Math.Round(value / step) * step;
            return Math.Abs(value - nearest) <= 0.001f;
        }

        static bool GapIncludes(float actual, float requested, float step) =>
            actual >= requested - 0.001f && actual < requested + step + 0.001f;

        var geometryGrid = 2.5f * FastReport.Utils.Units.Millimeters;

        static bool HasDarkPixelNear(Bitmap image, float x, float y)
        {
            var centerX = (int)Math.Round(x);
            var centerY = (int)Math.Round(y);
            for (var dy = -1; dy <= 1; dy++)
            for (var dx = -1; dx <= 1; dx++)
            {
                var pixelX = centerX + dx;
                var pixelY = centerY + dy;
                if (pixelX < 0 || pixelY < 0 || pixelX >= image.Width || pixelY >= image.Height) continue;
                var pixel = image.GetPixel(pixelX, pixelY);
                if (pixel.R < 128 && pixel.G < 128 && pixel.B < 128) return true;
            }
            return false;
        }

        static MemoryStream Document(string body)
        {
            var stream = new MemoryStream();
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
            using (var writer = new StreamWriter(zip.CreateEntry("word/document.xml").Open(), new UTF8Encoding(false)))
                writer.Write("<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>" + body + "</w:body></w:document>");
            stream.Position = 0;
            return stream;
        }

        static MemoryStream StyledDocument(string body, string styles, string theme)
        {
            var stream = new MemoryStream();
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
            {
                foreach (var item in new[]
                {
                    ("word/document.xml", "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>" + body + "</w:body></w:document>"),
                    ("word/styles.xml", styles),
                    ("word/theme/theme1.xml", theme)
                })
                using (var writer = new StreamWriter(zip.CreateEntry(item.Item1).Open(), new UTF8Encoding(false)))
                    writer.Write(item.Item2);
            }
            stream.Position = 0;
            return stream;
        }

        static MemoryStream Package(params (string Path, byte[] Data)[] parts)
        {
            var stream = new MemoryStream();
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
                foreach (var part in parts)
                {
                    using var entry = zip.CreateEntry(part.Path).Open();
                    entry.Write(part.Data, 0, part.Data.Length);
                }
            stream.Position = 0;
            return stream;
        }

        static byte[] Utf8(string value) => new UTF8Encoding(false).GetBytes(value);

        static string ExportText(Report report)
        {
            using var result = new MemoryStream();
            using (var export = new PDFExport()) report.Export(export, result);
            var pdfPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pdf");
            File.WriteAllBytes(pdfPath, result.ToArray());
            try
            {
                var start = new ProcessStartInfo("pdftotext", $"-layout \"{pdfPath}\" -")
                {
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    UseShellExecute = false,
                    StandardOutputEncoding = Encoding.UTF8
                };
                using var process = Process.Start(start) ?? throw new Exception("Could not start pdftotext.");
                var rendered = process.StandardOutput.ReadToEnd();
                var errors = process.StandardError.ReadToEnd();
                process.WaitForExit();
                Check(process.ExitCode == 0, "pdftotext failed: " + errors);
                return rendered;
            }
            finally { File.Delete(pdfPath); }
        }

        DocxAssemblyInitializer.Register();
        DocxAssemblyInitializer.Register();
        using var designer = new Designer();
        var plugin = designer.Plugins.OfType<DocxImportPlugin>().Single();
        var expectedFilter = FastReport.Utils.Res.Get("FileFilters,DocxFile");
        Check(plugin.Filter == expectedFilter && plugin.Filter.EndsWith("|*.docx", StringComparison.Ordinal),
            "DOCX filter must use FastReport's complete localized resource.");
        var originalUiCulture = Thread.CurrentThread.CurrentUICulture;
        try
        {
            foreach (var cultureName in new[] { "en-US", "ru-RU" })
            {
                Thread.CurrentThread.CurrentUICulture = System.Globalization.CultureInfo.GetCultureInfo(cultureName);
                var cultureFilter = FastReport.Utils.Res.Get("FileFilters,DocxFile");
                Check(!string.IsNullOrWhiteSpace(cultureFilter) &&
                      cultureFilter.EndsWith("|*.docx", StringComparison.Ordinal),
                    $"FastReport DOCX filter resource is invalid under {cultureName}: {cultureFilter}");
                Console.WriteLine($"FastReport DOCX filter ({cultureName}): {cultureFilter}");
            }
        }
        finally { Thread.CurrentThread.CurrentUICulture = originalUiCulture; }
        Console.WriteLine("DOCX filters: " + string.Join(", ", designer.Plugins.OfType<ImportPlugin>().Where(p => p.Filter.Contains("*.docx")).Select(p => p.GetType().FullName)));

        using var report = new Report();
        using var doc = Document("<w:p><w:r><w:rPr><w:b/><w:i/><w:u w:val=\"single\"/></w:rPr><w:t xml:space=\"preserve\">A &lt;b&gt; &amp; [Date] </w:t></w:r><w:r><w:rPr><w:b w:val=\"0\"/></w:rPr><w:t>plain</w:t><w:tab/><w:t>tab</w:t><w:br/><w:t>end</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>one</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>two</w:t></w:r></w:p></w:tc></w:tr></w:tbl>");
        plugin.LoadReport(report, doc);
        Check(doc.CanRead, "Import closed the caller's stream.");
        var textObjects = report.AllObjects.OfType<TextObject>().ToArray();
        Check(textObjects.Length == 3, "The paragraph and table cells should remain accessible as text objects.");
        var tableObjects = report.AllObjects.OfType<TableObject>().ToArray();
        Check(tableObjects.Length == 1, "The DOCX table should become one native TableObject.");
        var dataBand = report.AllObjects.OfType<DataBand>().Single();
        Check(dataBand.DataSource == null && !report.AllObjects.OfType<ReportTitleBand>().Any() &&
              !report.AllObjects.OfType<ChildBand>().Any() && dataBand.Objects.Count == 2,
            "All imported blocks must be placed directly in one unbound DataBand.");
        var text = textObjects[0];
        Check(text.Text.Contains("<span style=\"font-weight:bold;font-style:italic;text-decoration:underline\">A &lt;b&gt; &amp; [Date] </span>plain") &&
              text.TextRenderType == TextRenderType.HtmlParagraph,
            "Mixed paragraph formatting was not represented with HtmlParagraph: " + text.Text);
        var simpleTable = tableObjects[0];
        Check(simpleTable.ColumnCount == 2 && simpleTable.RowCount == 1 &&
              simpleTable[0, 0].Text == "one" && simpleTable[1, 0].Text == "two",
            "The native table cells were not populated in their expected positions.");
        Check(textObjects.All(t => !t.AllowExpressions && t.TextRenderType != TextRenderType.HtmlTags) &&
              simpleTable[0, 0].TextRenderType != TextRenderType.HtmlTags,
            "Unsafe expression or forbidden HtmlTags renderer settings.");
        Check(text.Height + 0.1f >= text.CalcHeight(),
            "The paragraph object is shorter than its measured content.");
        Check(simpleTable[0, 0].Border.Lines == BorderLines.None &&
              simpleTable[1, 0].Border.Lines == BorderLines.None,
            "Table cells without specified borders must not gain visible borders.");
        Check(report.Prepare(), "Report preparation failed.");
        var rendered = ExportText(report);
        Console.WriteLine("PDF text: " + rendered);
        Check(rendered.Contains("A <b> & [Date]"), "HTML entities or literal angle brackets did not render correctly.");
        Check(rendered.Contains("plain"), "Plain text missing.");
        using var frx = new MemoryStream();
        report.Save(frx);
        frx.Position = 0;
        using var reloaded = new Report();
        reloaded.Load(frx);
        var savedTexts = reloaded.AllObjects.OfType<TextObject>().ToArray();
        var savedTable = reloaded.AllObjects.OfType<TableObject>().Single();
        Check(savedTexts.Length == textObjects.Length &&
              savedTexts.Select(t => t.Text).SequenceEqual(textObjects.Select(t => t.Text)) &&
              savedTexts.All(t => !t.AllowExpressions && t.TextRenderType != TextRenderType.HtmlTags) &&
              reloaded.AllObjects.OfType<TableObject>().SelectMany(table =>
                  Enumerable.Range(0, table.RowCount).SelectMany(row =>
                      Enumerable.Range(0, table.ColumnCount).Select(column => table[column, row])))
                  .All(cell => cell.TextRenderType != TextRenderType.HtmlTags) &&
              savedTable[0, 0].Text == "one" && savedTable[1, 0].Text == "two" &&
              reloaded.AllObjects.OfType<DataBand>().Count() == 1 &&
              reloaded.AllObjects.OfType<DataBand>().Single().DataSource == null &&
              !reloaded.AllObjects.OfType<ReportTitleBand>().Any() &&
              !reloaded.AllObjects.OfType<ChildBand>().Any(),
            "FRX round trip changed imported text, table structure, or unbound DataBand layout.");

        using var invalid = Document("<w:p>");
        try { plugin.LoadReport(report, invalid); throw new Exception("Invalid XML was accepted."); }
        catch (System.Xml.XmlException) { }
        Check(report.AllObjects.OfType<TextObject>().Select(t => t.Text).SequenceEqual(textObjects.Select(t => t.Text)),
            "Failed import modified the report.");

        var styles = "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme=\"minorHAnsi\" w:hAnsiTheme=\"minorHAnsi\"/><w:sz w:val=\"20\"/></w:rPr></w:rPrDefault>" +
            "<w:pPrDefault><w:pPr><w:jc w:val=\"left\"/></w:pPr></w:pPrDefault></w:docDefaults>" +
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\"/><w:sz w:val=\"24\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Base\"><w:basedOn w:val=\"Normal\"/><w:pPr><w:jc w:val=\"both\"/><w:ind w:left=\"720\"/><w:spacing w:before=\"120\" w:after=\"180\"/></w:pPr><w:rPr><w:b/><w:i/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Derived\"><w:basedOn w:val=\"Base\"/></w:style>" +
            "<w:style w:type=\"character\" w:styleId=\"Emphasis\"><w:rPr><w:u w:val=\"single\"/><w:strike/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Other\"><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"28\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"ThemeOnly\"/>" +
            "</w:styles>";
        var theme = "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:themeElements><a:fontScheme name=\"Test\">" +
            "<a:majorFont><a:latin typeface=\"Cambria\"/></a:majorFont><a:minorFont><a:latin typeface=\"Calibri\"/></a:minorFont>" +
            "</a:fontScheme></a:themeElements></a:theme>";
        using var styledDoc = StyledDocument(
            "<w:p><w:pPr><w:pStyle w:val=\"Derived\"/></w:pPr>" +
            "<w:r><w:t>inherited</w:t></w:r>" +
            "<w:r><w:rPr><w:rStyle w:val=\"Emphasis\"/></w:rPr><w:t xml:space=\"preserve\"> emphasized</w:t></w:r>" +
            "<w:r><w:rPr><w:b w:val=\"0\"/><w:i w:val=\"0\"/></w:rPr><w:t>plain</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Other\"/></w:pPr><w:r><w:t>other font</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Derived\"/></w:pPr></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"ThemeOnly\"/></w:pPr><w:r><w:t>theme default</w:t></w:r></w:p>" +
            "<w:p><w:r><w:rPr><w:b/><w:i/><w:u w:val=\"single\"/><w:strike/></w:rPr><w:t>uniform styles</w:t></w:r></w:p>" +
            "<w:p><w:r><w:t>x</w:t></w:r><w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:t>2</w:t></w:r></w:p>" +
            "<w:tbl><w:tr><w:tc><w:p><w:pPr><w:pStyle w:val=\"Derived\"/></w:pPr><w:r><w:t>cell font</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>" +
            "<w:sectPr><w:pgSz w:w=\"11910\" w:h=\"16840\"/><w:pgMar w:top=\"1040\" w:bottom=\"280\" w:left=\"992\" w:right=\"992\"/></w:sectPr>",
            styles, theme);
        using var styledReport = new Report();
        plugin.LoadReport(styledReport, styledDoc);
        var styledBand = styledReport.AllObjects.OfType<DataBand>().Single();
        var styledTexts = styledBand.Objects.OfType<TextObject>().ToArray();
        Check(styledTexts.Length == 5 && styledTexts.All(textObject => !string.IsNullOrEmpty(textObject.Text)),
            "Empty Word paragraphs must not produce empty TextObjects.");
        Check(styledTexts[0].Text.Contains("font-weight:bold") && styledTexts[0].Text.Contains("font-style:italic") &&
              styledTexts[0].Text.Contains("text-decoration:underline line-through") &&
              styledTexts[0].Text.EndsWith("plain", StringComparison.Ordinal) &&
              styledTexts[0].TextRenderType == TextRenderType.HtmlParagraph,
            "Inherited paragraph and character formatting was not resolved: " + styledTexts[0].Text);
        Check(styledTexts[0].HorzAlign == HorzAlign.Justify &&
              IsGridMultiple(styledTexts[0].Left, geometryGrid) && styledTexts[0].Left >= 48 &&
              styledTexts[0].Left < 48 + geometryGrid &&
              IsGridMultiple(styledTexts[0].Top, geometryGrid) && styledTexts[0].Top >= 8 &&
              styledTexts[0].Top < 8 + geometryGrid &&
              Math.Abs(styledTexts[0].Font.SizeInPoints - 12) < 0.1f &&
              styledTexts[0].Font.Name == "Times New Roman",
            "Paragraph style alignment, indentation, spacing, or inherited font was not applied.");
        Check(styledTexts[1].HorzAlign == HorzAlign.Center &&
              Math.Abs(styledTexts[1].Font.SizeInPoints - 14) < 0.1f &&
              styledTexts[1].Font.Name == "Arial" &&
              styledTexts[1].TextRenderType == TextRenderType.Default,
            "Direct paragraph style font and alignment were not applied.");
        Check(styledTexts[2].Font.Name == "Calibri" &&
              Math.Abs(styledTexts[2].Font.SizeInPoints - 10) < 0.1f &&
              styledTexts[2].TextRenderType == TextRenderType.Default &&
              GapIncludes(styledTexts[2].Top - styledTexts[1].Top - styledTexts[1].Height, 40, geometryGrid),
            "The document-default theme font was not resolved.");
        Check(styledTexts[3].Text == "uniform styles" &&
              styledTexts[3].TextRenderType == TextRenderType.Default &&
              styledTexts[3].Font.Style.HasFlag(FontStyle.Bold) &&
              styledTexts[3].Font.Style.HasFlag(FontStyle.Italic) &&
              styledTexts[3].Font.Style.HasFlag(FontStyle.Underline) &&
              styledTexts[3].Font.Style.HasFlag(FontStyle.Strikeout),
            "Uniform run formatting must be stored on the TextObject font without HTML.");
        Check(styledTexts[4].TextRenderType == TextRenderType.HtmlParagraph &&
              styledTexts[4].Text.Contains("vertical-align:super"),
            "Superscript text must use HtmlParagraph.");
        var styledCell = styledReport.AllObjects.OfType<TableObject>().Single()[0, 0];
        Check(styledCell.Font.Name == "Times New Roman" &&
              Math.Abs(styledCell.Font.SizeInPoints - 12) < 0.1f &&
              styledCell.Text == "cell font" &&
              styledCell.TextRenderType == TextRenderType.Default &&
              styledCell.Font.Style.HasFlag(FontStyle.Bold) &&
              styledCell.Font.Style.HasFlag(FontStyle.Italic),
            "Inherited paragraph formatting and fonts were not applied inside table cells.");
        var styledPage = (ReportPage)styledReport.Pages[0];
        Check(Math.Abs(styledPage.PaperWidth - 11910 * 25.4f / 1440f) < 0.1f &&
              Math.Abs(styledPage.PaperHeight - 16840 * 25.4f / 1440f) < 0.1f &&
              Math.Abs(styledPage.LeftMargin - 992 * 25.4f / 1440f) < 0.1f &&
              Math.Abs(styledPage.TopMargin - 1040 * 25.4f / 1440f) < 0.1f &&
              Math.Abs(styledPage.BottomMargin - 280 * 25.4f / 1440f) < 0.1f,
            "DOCX page size or margins were not applied to the report page.");

        using var textBoxBorderDoc = Document(
            "<w:p><w:r><w:drawing><wps:wsp xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
            "<wps:spPr><a:ln w=\"6096\"><a:solidFill><a:srgbClr val=\"336699\"/></a:solidFill></a:ln></wps:spPr>" +
            "<wps:txbx><w:txbxContent><w:p><w:r><w:t>framed text</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></w:drawing></w:r></w:p>" +
            "<w:p><w:r><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" stroked=\"true\" strokeweight=\".5pt\" strokecolor=\"#990000\">" +
            "<v:textbox><w:txbxContent><w:p><w:r><w:t>VML framed text</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>" +
            "<w:p><w:r><w:t>unframed text</w:t></w:r></w:p>");
        using var textBoxBorderReport = new Report();
        plugin.LoadReport(textBoxBorderReport, textBoxBorderDoc);
        var borderTexts = textBoxBorderReport.AllObjects.OfType<TextObject>().ToArray();
        Check(borderTexts.Length == 3 &&
              borderTexts[0].Border.Lines == BorderLines.All &&
              borderTexts[0].Border.TopLine.Color.R == 0x33 &&
              borderTexts[1].Border.Lines == BorderLines.All &&
              borderTexts[1].Border.TopLine.Color.R == 0x99 &&
              borderTexts[2].Border.Lines == BorderLines.None,
            "DrawingML/VML text-box frames must be applied from source geometry, not text content.");
        Check(borderTexts.All(textObject => textObject.TextRenderType != TextRenderType.HtmlTags),
            "Text-box border handling must not enable HtmlTags.");

        byte[] imageBytes;
        using (var bitmap = new Bitmap(4, 2))
        using (var imageStream = new MemoryStream())
        {
            bitmap.SetPixel(0, 0, Color.Red);
            bitmap.Save(imageStream, System.Drawing.Imaging.ImageFormat.Png);
            imageBytes = imageStream.ToArray();
        }
        var imageDrawing = "<w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\">" +
            "<wp:extent cx=\"1905000\" cy=\"952500\"/><wp:graphic><a:graphicData xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
            "<a:pic><a:blipFill><a:blip r:embed=\"IMAGE_REL\"/></a:blipFill></a:pic></a:graphicData></wp:graphic></wp:inline></w:drawing>";
        var imageDocXml = "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
            "<w:body><w:p><w:r><w:t>before picture</w:t>" + imageDrawing.Replace("IMAGE_REL", "rImage") +
            "<w:t>after picture</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"5\"/></w:numPr></w:pPr><w:r><w:t>first numbered item</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"5\"/></w:numPr></w:pPr><w:r><w:t>second numbered item</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"6\"/></w:numPr></w:pPr><w:r><w:t>bullet item</w:t></w:r></w:p>" +
            string.Concat(Enumerable.Repeat("<w:p><w:r><w:t>Page-flow content for repeating header fixture.</w:t></w:r></w:p>", 50)) +
            "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rHeader\"/><w:footerReference w:type=\"default\" r:id=\"rFooter\"/>" +
            "<w:pgSz w:w=\"11910\" w:h=\"16840\"/><w:pgMar w:top=\"720\" w:bottom=\"720\" w:left=\"992\" w:right=\"992\"/></w:sectPr></w:body></w:document>";
        var headerXml = "<w:hdr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
            "<w:p><w:r><w:t>REPEATING HEADER</w:t></w:r></w:p><w:p><w:fldSimple w:instr=\"PAGE\"/></w:p>" +
            "<w:p><w:r><w:t>Page </w:t></w:r><w:fldSimple w:instr=\"PAGE\"><w:r><w:t>1</w:t></w:r></w:fldSimple>" +
            "<w:r><w:t> / </w:t></w:r><w:fldSimple w:instr=\"NUMPAGES\"><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p>" +
            "<w:p><w:r>" + imageDrawing.Replace("IMAGE_REL", "rHeaderImage") + "</w:r></w:p></w:hdr>";
        var footerXml = "<w:ftr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:p><w:fldSimple w:instr=\"NUMPAGES\"/></w:p></w:ftr>";
        var numberingXml = "<w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"3\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1)\"/><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr></w:lvl></w:abstractNum>" +
            "<w:abstractNum w:abstractNumId=\"1\"><w:lvl w:ilvl=\"0\"><w:numFmt w:val=\"bullet\"/><w:lvlText w:val=\"•\"/></w:lvl></w:abstractNum>" +
            "<w:num w:numId=\"5\"><w:abstractNumId w:val=\"0\"/></w:num><w:num w:numId=\"6\"><w:abstractNumId w:val=\"1\"/></w:num></w:numbering>";
        var documentRelationships = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rImage\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/main.png\"/>" +
            "<Relationship Id=\"rHeader\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/header\" Target=\"header1.xml\"/>" +
            "<Relationship Id=\"rFooter\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer\" Target=\"footer1.xml\"/>" +
            "</Relationships>";
        var headerRelationships = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rHeaderImage\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/header.png\"/>" +
            "</Relationships>";
        using var featuresDoc = Package(
            ("word/document.xml", Utf8(imageDocXml)),
            ("word/_rels/document.xml.rels", Utf8(documentRelationships)),
            ("word/numbering.xml", Utf8(numberingXml)),
            ("word/header1.xml", Utf8(headerXml)),
            ("word/_rels/header1.xml.rels", Utf8(headerRelationships)),
            ("word/footer1.xml", Utf8(footerXml)),
            ("word/media/main.png", imageBytes),
            ("word/media/header.png", imageBytes));
        using var featuresReport = new Report();
        plugin.LoadReport(featuresReport, featuresDoc);
        var featureBand = featuresReport.AllObjects.OfType<DataBand>().Single();
        var featureImages = featureBand.Objects.OfType<PictureObject>().ToArray();
        var featureTexts = featureBand.Objects.OfType<TextObject>().ToArray();
        Check(featureImages.Length == 1 && featureImages[0].Width >= featureImages[0].Height &&
              featureImages[0].SizeMode == PictureBoxSizeMode.Zoom &&
              featureTexts.Any(textObject => textObject.Text == "before picture") &&
              featureTexts.Any(textObject => textObject.Text == "after picture"),
            "Inline DOCX image was not imported in sequence as a proportional PictureObject.");
        Check(featureTexts.Any(textObject => textObject.Text == "3)\tfirst numbered item") &&
              featureTexts.Any(textObject => textObject.Text == "4)\tsecond numbered item") &&
              featureTexts.Any(textObject => textObject.Text == "•\tbullet item"),
            "DOCX numbering definitions or list counters were not applied.");
        var featurePage = (ReportPage)featuresReport.Pages[0];
        Check(featurePage.PageHeader != null && featurePage.PageFooter != null &&
              featurePage.PageHeader.Objects.OfType<PictureObject>().Count() == 1 &&
              featurePage.PageHeader.Objects.OfType<TextObject>().Any(textObject =>
                  textObject.Text == "[Page#]" && textObject.AllowExpressions) &&
              featurePage.PageHeader.Objects.OfType<TextObject>().Any(textObject =>
                  textObject.Text == "Page 1 / 2" && !textObject.AllowExpressions) &&
              featurePage.PageFooter.Objects.OfType<TextObject>().Any(textObject =>
                  textObject.Text == "[TotalPages]" && textObject.AllowExpressions),
            "Repeating page header/footer images or isolated page-number fields were not imported.");
        Check(featuresReport.Prepare() && featuresReport.PreparedPages.Count > 1,
            "Header/footer fixture did not paginate.");
        var featurePdf = ExportText(featuresReport);
        var pageNumberMatches = System.Text.RegularExpressions.Regex.Matches(
            featurePdf, "REPEATING HEADER\\s+(\\d+)")
            .Cast<System.Text.RegularExpressions.Match>()
            .Select(match => int.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture))
            .ToArray();
        Check(pageNumberMatches.Length == featuresReport.PreparedPages.Count &&
              pageNumberMatches.First() == 1 && pageNumberMatches.Last() == pageNumberMatches.Length,
            "FastReport page header did not repeat on every prepared page.");
        Check(!featurePdf.Contains("[Page#]") && !featurePdf.Contains("[TotalPages]") &&
              featuresReport.DoublePass,
            "Dynamic page number fields did not render on each page.");
        using (var featureFrx = new MemoryStream())
        {
            featuresReport.Save(featureFrx);
            featureFrx.Position = 0;
            using var featureReloaded = new Report();
            featureReloaded.Load(featureFrx);
            var loadedPage = (ReportPage)featureReloaded.Pages[0];
            Check(featureReloaded.AllObjects.OfType<PictureObject>().Count() == 2 &&
                  loadedPage.PageHeader != null && loadedPage.PageFooter != null &&
                  loadedPage.PageHeader.Objects.OfType<TextObject>().Any(textObject => textObject.Text == "[Page#]") &&
                  featureReloaded.Prepare() &&
                  featureReloaded.AllObjects.OfType<PictureObject>().All(picture => picture.Image != null),
                "FRX round trip lost images, repeating bands, or page-number fields.");
        }

        using var portraitDocument = Document(
            "<w:p><w:r><w:t>portrait orientation</w:t></w:r></w:p>" +
            "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\" w:orient=\"portrait\"/>" +
            "<w:pgMar w:left=\"720\" w:right=\"720\" w:top=\"900\" w:bottom=\"900\"/></w:sectPr>");
        using var portraitReport = new Report();
        plugin.LoadReport(portraitReport, portraitDocument);
        var portraitPage = (ReportPage)portraitReport.Pages[0];
        Check(!portraitPage.Landscape &&
              Math.Abs(portraitPage.PaperWidth - 11906 * 25.4f / 1440f) < 0.1f &&
              Math.Abs(portraitPage.PaperHeight - 16838 * 25.4f / 1440f) < 0.1f &&
              Math.Abs(portraitPage.LeftMargin - 720 * 25.4f / 1440f) < 0.1f &&
              Math.Abs(portraitPage.TopMargin - 900 * 25.4f / 1440f) < 0.1f,
            "Portrait orientation changed the source page dimensions or margins.");
        using (var portraitFrx = new MemoryStream())
        {
            portraitReport.Save(portraitFrx);
            portraitFrx.Position = 0;
            using var portraitReloaded = new Report();
            portraitReloaded.Load(portraitFrx);
            var reloadedPage = (ReportPage)portraitReloaded.Pages[0];
            Check(!reloadedPage.Landscape &&
                  Math.Abs(reloadedPage.PaperWidth - portraitPage.PaperWidth) < 0.1f &&
                  Math.Abs(reloadedPage.PaperHeight - portraitPage.PaperHeight) < 0.1f,
                "Portrait orientation or page dimensions changed after FRX round trip.");
        }

        const string mergedCellText =
            "This merged cell contains enough words to wrap across several lines and must not be clipped when the source table spans both columns and rows.";
        using var wrappedTableDocument = Document(
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"900\"/><w:gridCol w:w=\"900\"/></w:tblGrid>" +
            "<w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/><w:vMerge w:val=\"restart\"/></w:tcPr>" +
            "<w:p><w:r><w:t>" + mergedCellText + "</w:t></w:r></w:p></w:tc></w:tr>" +
            "<w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>");
        using var wrappedTableReport = new Report();
        plugin.LoadReport(wrappedTableReport, wrappedTableDocument);
        var wrappedTable = wrappedTableReport.AllObjects.OfType<TableObject>().Single();
        var wrappedCell = wrappedTable[0, 0];
        var wrappedWidth = wrappedTable.Columns[0].Width + wrappedTable.Columns[1].Width;
        var wrappedActualHeight = wrappedTable.Rows[0].Height + wrappedTable.Rows[1].Height;
        using var probeReport = new Report();
        var probePage = new ReportPage();
        probeReport.Pages.Add(probePage);
        var probeBand = new DataBand();
        probePage.Bands.Add(probeBand);
        var probeTable = new TableObject { ColumnCount = 1, RowCount = 1 };
        probeTable.Columns[0].Width = wrappedWidth;
        probeBand.Objects.Add(probeTable);
        var nativeHeightProbe = probeTable[0, 0];
        nativeHeightProbe.Text = wrappedCell.Text;
        nativeHeightProbe.Font = wrappedCell.Font;
        nativeHeightProbe.Padding = wrappedCell.Padding;
        nativeHeightProbe.WordWrap = wrappedCell.WordWrap;
        nativeHeightProbe.TextRenderType = wrappedCell.TextRenderType;
        nativeHeightProbe.AllowExpressions = wrappedCell.AllowExpressions;
        var nativeRequiredHeight = nativeHeightProbe.CalcHeight();
        Check(Math.Abs(nativeHeightProbe.Width - wrappedWidth) < 0.01f &&
              wrappedCell.ColSpan == 2 && wrappedCell.RowSpan == 2 &&
              nativeRequiredHeight > 40 && wrappedActualHeight + 0.1f >= nativeRequiredHeight,
            "A wrapped vertically and horizontally merged cell was assigned too little height.");
        Check(Math.Abs(wrappedCell.Width - wrappedWidth) < 0.01f &&
              nativeRequiredHeight > 40 && wrappedActualHeight + 0.1f >= nativeRequiredHeight &&
              wrappedActualHeight < nativeRequiredHeight + geometryGrid + 0.1f,
            "Merged cell height must be calculated by FastReport at the full spanned width and snapped to the grid.");
        Check(wrappedTableReport.Prepare() && wrappedTableReport.PreparedPages.Count == 1,
            "The wrapped merged-cell report did not prepare as one page.");
        var wrappedPdfText = System.Text.RegularExpressions.Regex.Replace(
            ExportText(wrappedTableReport), @"\s+", " ");
        Check(wrappedPdfText.Contains(mergedCellText),
            "Wrapped merged-cell content was clipped during report preparation.");

        using var formattedCellDoc = Document(
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:tc><w:p>" +
            "<w:r><w:rPr><w:sz w:val=\"36\"/><w:b/></w:rPr><w:t>Large bold words that wrap across lines</w:t></w:r>" +
            "<w:r><w:rPr><w:sz w:val=\"18\"/></w:rPr><w:t> and smaller words too.</w:t></w:r>" +
            "</w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:fldSimple w:instr=\"NUMPAGES \\* Arabic\">" +
            "<w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:tc></w:tr>" +
            "<w:tr><w:tc><w:p><w:fldSimple w:instr=\"PAGE\"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:tc></w:tr></w:tbl>");
        using var formattedCellReport = new Report();
        plugin.LoadReport(formattedCellReport, formattedCellDoc);
        var formattedTable = formattedCellReport.AllObjects.OfType<TableObject>().Single();
        var formattedCell = formattedTable[0, 0];
        Check(formattedCell.TextRenderType == TextRenderType.HtmlParagraph &&
              formattedCell.CalcHeight() > 18 &&
              formattedTable.Rows[0].Height + 0.1f >= formattedCell.CalcHeight() &&
              formattedTable[0, 1].Text == "[TotalPages]" && formattedTable[0, 1].AllowExpressions &&
              formattedTable[0, 2].Text == "[Page#]" && formattedTable[0, 2].AllowExpressions &&
              formattedCellReport.Prepare(),
            "FastReport measurement must handle mixed formatting and dynamic fields in table cells.");

        var tableImageDoc = "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
            "<w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell text</w:t>" + imageDrawing.Replace("IMAGE_REL", "rImage") +
            "</w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>";
        using var tableImagePackage = Package(
            ("word/document.xml", Utf8(tableImageDoc)),
            ("word/_rels/document.xml.rels", Utf8(
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rImage\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/main.png\"/>" +
                "</Relationships>")),
            ("word/media/main.png", imageBytes));
        using var tableImageReport = new Report();
        plugin.LoadReport(tableImageReport, tableImagePackage);
        Check(tableImageReport.AllObjects.OfType<TableObject>().Single()[0, 0].Text == "cell text" &&
              !tableImageReport.AllObjects.OfType<PictureObject>().Any(),
            "Table image should be skipped without losing cell text.");

        using var fieldDoc = Document(
            "<w:p><w:r><w:rPr><w:sz w:val=\"28\"/><w:b/></w:rPr><w:t xml:space=\"preserve\"> </w:t></w:r>" +
            "<w:fldSimple w:instr=\" page \\* MERGEFORMAT \"><w:r><w:rPr><w:sz w:val=\"28\"/><w:b/></w:rPr><w:t>1</w:t></w:r></w:fldSimple></w:p>" +
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> NUMPAGES \\* Arabic </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:rPr><w:sz w:val=\"32\"/><w:i/></w:rPr><w:t>2</w:t></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>" +
            "<w:p><w:r><w:rPr><w:sz w:val=\"24\"/><w:u w:val=\"single\"/></w:rPr><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
            "<w:r><w:instrText>PAGE \\* MERGEFORMAT</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
        using var fieldReport = new Report();
        plugin.LoadReport(fieldReport, fieldDoc);
        var fieldTexts = fieldReport.AllObjects.OfType<DataBand>().Single().Objects.OfType<TextObject>().ToArray();
        Check(fieldTexts.Length == 3 && fieldTexts[0].Text.Trim() == "[Page#]" &&
              fieldTexts[0].AllowExpressions && fieldTexts[0].TextRenderType == TextRenderType.Default &&
              Math.Abs(fieldTexts[0].Font.Size - 14) < 0.1f && fieldTexts[0].Font.Bold &&
              fieldTexts[1].Text == "[TotalPages]" && fieldTexts[1].AllowExpressions &&
              Math.Abs(fieldTexts[1].Font.Size - 16) < 0.1f && fieldTexts[1].Font.Italic &&
              fieldTexts[2].Text == "[Page#]" && Math.Abs(fieldTexts[2].Font.Size - 12) < 0.1f &&
              fieldTexts[2].Font.Underline && fieldReport.DoublePass,
            "Fields with switches must preserve dynamic expressions and result or begin-run formatting.");

        var borderStyles = "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"Normal\"/>" +
            "<w:style w:type=\"table\" w:styleId=\"Base\"><w:tblPr><w:tblBorders>" +
            "<w:top w:val=\"single\"/><w:bottom w:val=\"single\"/><w:left w:val=\"single\"/><w:right w:val=\"single\"/>" +
            "<w:insideH w:val=\"single\"/><w:insideV w:val=\"single\"/></w:tblBorders></w:tblPr></w:style>" +
            "<w:style w:type=\"table\" w:styleId=\"Grid\"><w:basedOn w:val=\"Base\"/><w:tcPr><w:tcBorders><w:top w:val=\"none\"/></w:tcBorders></w:tcPr></w:style></w:styles>";
        using var bordersDoc = StyledDocument(
            "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>none</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
            "<w:tbl><w:tblPr><w:tblStyle w:val=\"Grid\"/></w:tblPr><w:tr><w:tc><w:p><w:r><w:t>grid</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
            "<w:tbl><w:tblPr><w:tblBorders><w:top w:val=\"single\"/></w:tblBorders></w:tblPr><w:tr><w:tc><w:p><w:r><w:t>explicit</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
            borderStyles, "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"/>");
        using var bordersReport = new Report();
        plugin.LoadReport(bordersReport, bordersDoc);
        var borderTables = bordersReport.AllObjects.OfType<TableObject>().ToArray();
        Check(borderTables.Length == 3 && borderTables[0][0, 0].Border.Lines == BorderLines.None &&
              borderTables[1][0, 0].Border.Lines == (BorderLines.Bottom | BorderLines.Left | BorderLines.Right) &&
              borderTables[2][0, 0].Border.Lines == BorderLines.Top,
            "Table borders must inherit styles, honor cell overrides and default to no lines.");

        static string NumberedItem(int numberId, string text, int level = 0) =>
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"" + level + "\"/><w:numId w:val=\"" + numberId +
            "\"/></w:numPr></w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>";
        var numberingRegression = "<w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl>" +
            "<w:lvl w:ilvl=\"1\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.%2)\"/></w:lvl></w:abstractNum>" +
            "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"0\"/></w:num>" +
            "<w:num w:numId=\"3\"><w:abstractNumId w:val=\"0\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"7\"/></w:lvlOverride>" +
            "<w:lvlOverride w:ilvl=\"1\"><w:startOverride w:val=\"4\"/></w:lvlOverride></w:num>" +
            "<w:num w:numId=\"4\"><w:abstractNumId w:val=\"0\"/><w:lvlOverride w:ilvl=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"3\"/><w:numFmt w:val=\"upperLetter\"/><w:lvlText w:val=\"%1)\"/></w:lvl></w:lvlOverride></w:num>" +
            "<w:num w:numId=\"5\"><w:abstractNumId w:val=\"0\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"5\"/></w:lvlOverride></w:num></w:numbering>";
        using var numberedDoc = Package(
            ("word/document.xml", Utf8("<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>" +
                NumberedItem(1, "one") + NumberedItem(2, "two") + NumberedItem(3, "three") +
                NumberedItem(3, "four") + NumberedItem(1, "five") + NumberedItem(4, "six") +
                NumberedItem(2, "seven") + NumberedItem(4, "eight") +
                NumberedItem(1, "a", 1) + NumberedItem(2, "b", 1) + NumberedItem(1, "c", 1) +
                NumberedItem(2, "nine") + NumberedItem(2, "d", 1) +
                NumberedItem(1, "ten") + NumberedItem(1, "e", 1) +
                NumberedItem(3, "f", 1) + NumberedItem(3, "g", 1) + NumberedItem(3, "eleven") +
                NumberedItem(3, "h", 1) + NumberedItem(4, "i", 1) + NumberedItem(5, "j", 1) +
                "</w:body></w:document>")),
            ("word/numbering.xml", Utf8(numberingRegression)));
        using var numberedReport = new Report();
        plugin.LoadReport(numberedReport, numberedDoc);
        var numberedTexts = numberedReport.AllObjects.OfType<DataBand>().Single().Objects.OfType<TextObject>().Select(item => item.Text).ToArray();
        Check(numberedTexts.SequenceEqual(new[] {
            "1.\tone", "1.\ttwo", "7.\tthree", "8.\tfour", "2.\tfive", "C)\tsix",
            "2.\tseven", "D)\teight", "2.1)\ta", "2.1)\tb", "2.2)\tc",
            "3.\tnine", "3.1)\td", "3.\tten", "3.1)\te",
            "8.4)\tf", "8.5)\tg", "9.\televen", "9.4)\th", "D.1)\ti", "5.1)\tj"
        }), "Numbering instances must have independent counters, nested levels, and overrides.");

        var skippedImagesXml = "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:body><w:p><w:r><w:t>kept</w:t>" +
            imageDrawing.Replace("r:embed=\"IMAGE_REL\"", "r:link=\"external\"") +
            imageDrawing.Replace("IMAGE_REL", "missing") + imageDrawing.Replace("IMAGE_REL", "missingPart") +
            imageDrawing.Replace("IMAGE_REL", "invalid") + "</w:r></w:p></w:body></w:document>";
        var skippedRelations = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"external\" TargetMode=\"External\" Target=\"https://example.invalid/a.png\"/>" +
            "<Relationship Id=\"missingPart\" Target=\"media/missing.png\"/><Relationship Id=\"invalid\" Target=\"media/invalid.png\"/></Relationships>";
        using var skippedImagesDoc = Package(("word/document.xml", Utf8(skippedImagesXml)),
            ("word/_rels/document.xml.rels", Utf8(skippedRelations)), ("word/media/invalid.png", Utf8("not an image")));
        using var skippedImagesReport = new Report();
        plugin.LoadReport(skippedImagesReport, skippedImagesDoc);
        Check(skippedImagesReport.AllObjects.OfType<TextObject>().Any(item => item.Text == "kept") &&
              !skippedImagesReport.AllObjects.OfType<PictureObject>().Any(), "Invalid images must not abort import.");
        using var escapeDoc = Package(("word/document.xml", Utf8(skippedImagesXml)),
            ("word/_rels/document.xml.rels", Utf8("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"x\" Target=\"../../escape.png\"/></Relationships>")));
        try
        {
            using var escapeReport = new Report();
            plugin.LoadReport(escapeReport, escapeDoc);
            throw new Exception("Escaping package relationship was accepted.");
        }
        catch (InvalidDataException exception)
        {
            Check(exception.Message.Contains("escapes package root"), "Unexpected relationship error.");
        }
        using var oversizedImageDoc = Package(("word/document.xml", Utf8(skippedImagesXml)),
            ("word/_rels/document.xml.rels", Utf8(skippedRelations)),
            ("word/media/invalid.png", new byte[16 * 1024 * 1024 + 1]));
        try
        {
            using var oversizedReport = new Report();
            plugin.LoadReport(oversizedReport, oversizedImageDoc);
            throw new Exception("Oversized image was accepted.");
        }
        catch (InvalidDataException exception)
        {
            Check(exception.Message.Contains("16 MiB"), "Image size limit must remain a hard error.");
        }
        using var wideDoc = Document("<w:tbl><w:tr>" +
            string.Concat(Enumerable.Repeat("<w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc>", 100)) +
            "</w:tr></w:tbl>");
        using var wideReport = new Report();
        plugin.LoadReport(wideReport, wideDoc);
        var wideTable = wideReport.AllObjects.OfType<TableObject>().Single();
        Check(wideTable.ColumnCount == 100 && wideTable.Width > wideReport.AllObjects.OfType<DataBand>().Single().Width &&
              Enumerable.Range(0, wideTable.ColumnCount).All(index => wideTable.Columns[index].Width >= geometryGrid - 0.001f),
            "Wide tables must import all columns while preserving the grid.");

        const string oneCellTable =
            "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        using var spacingDoc = Document(
            "<w:p><w:r><w:t>before</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:spacing w:before=\"30\" w:after=\"60\" w:line=\"360\" w:lineRule=\"auto\"/></w:pPr></w:p>" +
            oneCellTable +
            "<w:p><w:pPr><w:spacing w:line=\"300\" w:lineRule=\"exact\"/></w:pPr></w:p>" +
            oneCellTable +
            "<w:p><w:pPr><w:spacing w:before=\"60\" w:after=\"90\"/></w:pPr><w:r><w:t>after</w:t></w:r></w:p>");
        using var spacingReport = new Report();
        plugin.LoadReport(spacingReport, spacingDoc);
        var spacingBand = spacingReport.AllObjects.OfType<DataBand>().Single();
        var spacingObjects = spacingBand.Objects.Cast<ReportComponentBase>().ToArray();
        var spacingParagraphs = spacingBand.Objects.OfType<TextObject>().ToArray();
        var spacingTables = spacingBand.Objects.OfType<TableObject>().ToArray();
        Check(spacingParagraphs.Length == 2 && spacingParagraphs.All(textObject => !string.IsNullOrEmpty(textObject.Text)) &&
              spacingObjects.Length == 4 && spacingTables.Length == 2,
            "Blank paragraphs must add spacing without becoming report objects.");
        Check(GapIncludes(spacingTables[0].Top - spacingParagraphs[0].Top -
                  spacingParagraphs[0].Height, 30, geometryGrid) &&
              GapIncludes(spacingTables[1].Top - spacingTables[0].Top -
                  spacingTables[0].Height, 20, geometryGrid) &&
              GapIncludes(spacingParagraphs[1].Top - spacingTables[1].Top -
                  spacingTables[1].Height, 4, geometryGrid) &&
              spacingBand.Height + 0.1f >= spacingParagraphs[1].Top + spacingParagraphs[1].Height + 6,
            "Blank-line height, paragraph spacing, or final band height was not preserved.");
        Check(spacingReport.AllObjects.OfType<ReportComponentBase>().All(component =>
                  IsGridMultiple(component.Top, geometryGrid) &&
                  IsGridMultiple(component.Left, geometryGrid) &&
                  IsGridMultiple(component.Height, geometryGrid) &&
                  IsGridMultiple(component.Width, geometryGrid)),
            "Imported text, table or band geometry is not aligned to the 0.25 cm grid.");

        using var longReport = new Report();
        using var longDoc = Document(string.Concat(Enumerable.Repeat("<w:p><w:r><w:t>Long text line</w:t></w:r></w:p>", 200)) + "<w:p><w:r><w:t>LAST-PARAGRAPH</w:t></w:r></w:p>");
        plugin.LoadReport(longReport, longDoc);
        Check(longReport.Prepare(), "Long report preparation failed.");
        Check(longReport.PreparedPages.Count > 1, "Long text did not paginate.");
        Check(ExportText(longReport).Contains("LAST-PARAGRAPH"), "Last paragraph lost during pagination.");

        using var realDoc = new MemoryStream();
        using (var word = WordprocessingDocument.Create(realDoc, DocumentFormat.OpenXml.WordprocessingDocumentType.Document, true))
        {
            var part = word.AddMainDocumentPart();
            part.Document = new W.Document(new W.Body(new W.Paragraph(new W.Run(new W.Text("Open XML package")))));
            part.Document.Save();
        }
        realDoc.Position = 0;
        using var realReport = new Report();
        plugin.LoadReport(realReport, realDoc);
        Check(realReport.AllObjects.OfType<TextObject>().Single().Text == "Open XML package", "Valid OPC package import failed.");

        using var mergedDoc = Document(
            "<w:tbl><w:tblPr><w:tblBorders><w:top w:val=\"single\" w:color=\"000000\" w:sz=\"8\"/>" +
            "<w:left w:val=\"single\" w:color=\"000000\" w:sz=\"8\"/><w:bottom w:val=\"single\" w:color=\"000000\" w:sz=\"8\"/>" +
            "<w:right w:val=\"single\" w:color=\"000000\" w:sz=\"8\"/><w:insideH w:val=\"single\" w:color=\"000000\" w:sz=\"8\"/>" +
            "<w:insideV w:val=\"single\" w:color=\"000000\" w:sz=\"8\"/></w:tblBorders></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"1440\"/><w:gridCol w:w=\"1440\"/></w:tblGrid>" +
            "<w:tr><w:trPr><w:trHeight w:val=\"300\"/></w:trPr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/><w:vMerge w:val=\"restart\"/></w:tcPr><w:p><w:r><w:t>VERTICALLY MERGED</w:t></w:r></w:p></w:tc></w:tr>" +
            "<w:tr><w:trPr><w:trHeight w:val=\"300\"/></w:trPr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr>" +
            "<w:tr><w:trPr><w:trHeight w:val=\"300\"/></w:trPr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr><w:p><w:r><w:t>HORIZONTAL SPAN</w:t></w:r></w:p></w:tc></w:tr></w:tbl>");
        using var mergedReport = new Report();
        plugin.LoadReport(mergedReport, mergedDoc);
        var mergedTable = mergedReport.AllObjects.OfType<TableObject>().Single();
        var verticalCell = mergedTable[0, 0];
        var horizontalCell = mergedTable[0, 2];
        Check(mergedTable.ColumnCount == 2 && mergedTable.RowCount == 3 &&
              verticalCell.Text == "VERTICALLY MERGED" && verticalCell.RowSpan == 2 &&
              verticalCell.ColSpan == 2 && horizontalCell.Text == "HORIZONTAL SPAN" &&
              horizontalCell.ColSpan == 2,
            "Vertical and horizontal DOCX merges were not represented as native table spans.");
        Check(verticalCell.Border.TopLine.Color.A == 255 && verticalCell.Border.TopLine.Color.R == 0 &&
              verticalCell.Border.TopLine.Color.G == 0 && verticalCell.Border.TopLine.Color.B == 0,
            "DOCX RGB border colors must be converted to opaque FastReport colors.");
        Check(mergedTable.Rows[0].Height + mergedTable.Rows[1].Height >= 40 &&
              verticalCell.Border.Lines == BorderLines.All,
            "Vertical and horizontal grid spans were not applied.");
        Check(verticalCell.Address.Y == 0 && horizontalCell.Address.Y == 2,
            "Horizontal span row positioning was lost.");
        Check(!mergedReport.AllObjects.OfType<ChildBand>().Any() &&
              mergedReport.AllObjects.OfType<DataBand>().Count() == 1,
            "Merged tables must remain inside the single data band.");
        Check(mergedReport.Prepare(), "Merged-cell fixture did not prepare.");
        var mergedPdf = ExportText(mergedReport);
        Check(mergedPdf.Contains("VERTICALLY MERGED") && mergedPdf.Contains("HORIZONTAL SPAN"),
            "Merged TableObject content did not render.");
        using (var mergedFrx = new MemoryStream())
        {
            mergedReport.Save(mergedFrx);
            mergedFrx.Position = 0;
            using var mergedReloaded = new Report();
            mergedReloaded.Load(mergedFrx);
            var reloadedTable = mergedReloaded.AllObjects.OfType<TableObject>().Single();
            Check(reloadedTable[0, 0].RowSpan == 2 && reloadedTable[0, 0].ColSpan == 2 &&
                  reloadedTable[0, 2].ColSpan == 2,
                "FRX round trip changed native table spans.");
        }

        var docPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".docx");
        using (var openingDoc = Document("<w:p><w:r><w:t>DESIGNER-IMPORT-CHECK</w:t></w:r></w:p>"))
            File.WriteAllBytes(docPath, openingDoc.ToArray());
        try
        {
            DocxDesignerImporter.Open(designer, docPath);
            var opened = designer.ActiveReport ?? designer.Report;
            Check(opened != null && opened.AllObjects.OfType<TextObject>().Any(t => t.Text.Contains("DESIGNER-IMPORT-CHECK") && !t.AllowExpressions),
                "Designer did not receive the imported report.");
            Check(opened!.AllObjects.OfType<DataBand>().Count() == 1 &&
                  opened.AllObjects.OfType<DataBand>().Single().DataSource == null &&
                  !opened.AllObjects.OfType<ReportTitleBand>().Any() &&
                  !opened.AllObjects.OfType<ChildBand>().Any(),
                "The designer report must use one unbound DataBand and no child bands.");
        }
        finally { File.Delete(docPath); }
        foreach (var fixture in args)
        {
            if (!File.Exists(fixture) || !fixture.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)) continue;
            using var fixtureReport = new Report();
            plugin.LoadReport(fixtureReport, fixture);
            var fixtureTexts = fixtureReport.AllObjects.OfType<TextObject>().ToArray();
            Check(fixtureTexts.Length > 0, "The provided template should retain its paragraph text.");
            var fixtureTables = fixtureReport.AllObjects.OfType<TableObject>().ToArray();
            Check(fixtureTables.Length > 0, "The provided template's DOCX tables were not imported as TableObjects.");
            var fixtureCells = fixtureTables.SelectMany(table =>
                Enumerable.Range(0, table.RowCount).SelectMany(row =>
                    Enumerable.Range(0, table.ColumnCount).Select(column => table[column, row]))).ToArray();
            Check(fixtureCells.Count(cell => cell.Border.Lines != BorderLines.None) > 20,
                "The provided template's native table cells were not given visible borders.");
            var fixtureBands = fixtureReport.AllObjects.OfType<DataBand>().Cast<BandBase>().ToArray();
            Check(fixtureBands.Length == 1 && fixtureBands[0] is DataBand &&
                  ((DataBand)fixtureBands[0]).DataSource == null &&
                  !fixtureReport.AllObjects.OfType<ChildBand>().Any(),
                "The provided template must be laid out in one unbound DataBand without child bands.");
            var fixtureParagraphs = fixtureBands[0].Objects.OfType<TextObject>().ToArray();
            Check(fixtureParagraphs.All(textObject => !string.IsNullOrEmpty(textObject.Text)),
                "Empty source paragraphs must not create standalone TextObjects.");
            var isRegistrationTemplate = fixtureParagraphs.Any(textObject => textObject.Text.Contains("Рабочее место:"));
            Check(fixtureReport.AllObjects.OfType<ReportComponentBase>().All(component =>
                    IsGridMultiple(component.Top, geometryGrid) &&
                    IsGridMultiple(component.Left, geometryGrid) &&
                    IsGridMultiple(component.Height, geometryGrid) &&
                    IsGridMultiple(component.Width, geometryGrid)),
                "The source report contains geometry outside the 0.25 cm grid.");
            Check(fixtureParagraphs.All(textObject => textObject.TextRenderType != TextRenderType.HtmlTags) &&
                  fixtureCells.All(cell => cell.TextRenderType != TextRenderType.HtmlTags),
                "The source report must not use the HtmlTags renderer.");
            var fixturePage = (ReportPage)fixtureReport.Pages[0];
            var isInventoryTemplate = fixturePage.Landscape && fixturePage.PageFooter != null;
            using var sourcePackage = WordprocessingDocument.Open(fixture, false);
            var sourceBody = sourcePackage.MainDocumentPart?.Document?.Body ??
                throw new InvalidDataException("Fixture has no document body.");
            var section = sourceBody.Elements<W.SectionProperties>().LastOrDefault() ??
                sourceBody.Descendants<W.SectionProperties>().LastOrDefault();
            var pageSize = section?.GetFirstChild<W.PageSize>();
            var pageMargins = section?.GetFirstChild<W.PageMargin>();
            var expectedWidth = pageSize?.Width?.Value * 25.4f / 1440f;
            var expectedHeight = pageSize?.Height?.Value * 25.4f / 1440f;
            var expectedLandscape = pageSize?.Orient?.Value == W.PageOrientationValues.Landscape ||
                (pageSize?.Orient == null && pageSize?.Width?.Value > pageSize?.Height?.Value);
            Check(expectedWidth.HasValue && expectedHeight.HasValue &&
                  fixturePage.Landscape == expectedLandscape &&
                  Math.Abs(fixturePage.PaperWidth - expectedWidth.Value) < 0.1f &&
                  Math.Abs(fixturePage.PaperHeight - expectedHeight.Value) < 0.1f &&
                  (pageMargins?.Left == null || Math.Abs(fixturePage.LeftMargin - pageMargins.Left.Value * 25.4f / 1440f) < 0.1f) &&
                  (pageMargins?.Right == null || Math.Abs(fixturePage.RightMargin - pageMargins.Right.Value * 25.4f / 1440f) < 0.1f) &&
                  (pageMargins?.Top == null || Math.Abs(fixturePage.TopMargin - pageMargins.Top.Value * 25.4f / 1440f) < 0.1f) &&
                  (pageMargins?.Bottom == null || Math.Abs(fixturePage.BottomMargin - pageMargins.Bottom.Value * 25.4f / 1440f) < 0.1f),
                "The sample DOCX page size and margins were not preserved.");
            if (isRegistrationTemplate)
            {
                Check(fixtureParagraphs.Count(textObject => textObject.Text.Contains("Рабочее место:")) == 1,
                    "Text from the source Word textbox must be imported once as a TextObject.");
                var workplace = fixtureParagraphs.Single(textObject => textObject.Text.Contains("Рабочее место:"));
                Check(workplace.Border.Lines == BorderLines.All && workplace.Border.TopLine.Width > 0,
                    "The source Word text-box outline was not applied to its TextObject.");
                Check(fixtureParagraphs.Any(textObject => textObject.Font.Name == "Times New Roman"),
                    "The source DOCX's inherited Times New Roman font was not applied.");
            }
            Check(fixtureBands[0].Height + 0.1f >=
                fixtureBands[0].Objects.Cast<ReportComponentBase>()
                    .Select(component => component.Top + component.Height).DefaultIfEmpty(0).Max(),
                "The data band is shorter than its laid-out objects.");
            var placedObjects = fixtureBands[0].Objects.Cast<ReportComponentBase>().ToArray();
            Check(placedObjects.Zip(placedObjects.Skip(1),
                    (current, next) => current.Top + current.Height <= next.Top + 0.1f).All(inOrder => inOrder),
                "The source paragraphs and tables are not placed in document order without overlap.");
            Check(placedObjects.OfType<TextObject>().All(textObject =>
                    textObject.Height + 0.1f >= textObject.CalcHeight()),
                "The provided template contains an undersized paragraph TextObject.");
            if (isRegistrationTemplate)
            {
                Check(fixtureTables.Zip(fixtureTables.Skip(1),
                        (current, next) => next.Top - current.Top - current.Height)
                        .Take(3).Any(gap => gap >= 18),
                    "The empty source paragraphs between the first tables did not preserve vertical gaps.");
                Check(fixtureCells.Any(t => t.Text.Contains("Изготовитель")) &&
                      fixtureCells.Any(t => t.Text.Contains("Дата выпуска")) &&
                      fixtureCells.Any(t => t.Text.Contains("Дата ввода в эксплуатацию")),
                    "The source table header cells were not imported separately.");
                var headerCells = fixtureCells.Where(t => t.Text.Contains("Изготовитель") ||
                    t.Text.Contains("Дата выпуска") || t.Text.Contains("Дата ввода в эксплуатацию")).ToArray();
                Check(headerCells.Length == 3 && headerCells.All(t => t.Table == headerCells[0].Table &&
                      t.Address.Y == headerCells[0].Address.Y) &&
                      headerCells.Select(t => t.Address.X).Distinct().Count() == 3,
                    "The source table header cells are not laid out in distinct columns.");
            }
            if (isInventoryTemplate)
            {
                Check(fixturePage.Landscape &&
                      Math.Abs(fixturePage.PaperWidth - 16838 * 25.4f / 1440f) < 0.1f &&
                      Math.Abs(fixturePage.PaperHeight - 11906 * 25.4f / 1440f) < 0.1f,
                    "The inventory template's landscape orientation or page dimensions were not preserved.");
                var pageNumber = fixturePage.PageFooter?.Objects.OfType<TextObject>()
                    .SingleOrDefault(textObject => textObject.Text.Contains("[Page#]"));
                Check(pageNumber != null && pageNumber.AllowExpressions &&
                      pageNumber.Text.IndexOf("245", StringComparison.Ordinal) < 0,
                    "The footer PAGE field must remain dynamic instead of importing the cached number 245.");
                var oversizedCell = fixtureCells.Single(cell =>
                    cell.Text.Contains("Проверка целостности электрического провода и вилки"));
                var requiredHeight = oversizedCell.CalcHeight();
                var actualHeight = Enumerable.Range(oversizedCell.Address.Y, oversizedCell.RowSpan)
                    .Sum(row => oversizedCell.Table.Rows[row].Height);
                Check(requiredHeight > 18 && actualHeight + 0.1f >= requiredHeight,
                    "A wrapped inventory table cell is shorter than its measured content.");
                foreach (var cell in fixtureCells.Where(cell => !string.IsNullOrWhiteSpace(cell.Text)))
                {
                    var cellHeight = Enumerable.Range(cell.Address.Y, cell.RowSpan)
                        .Sum(row => cell.Table.Rows[row].Height);
                    Check(cellHeight + 0.1f >= cell.CalcHeight(),
                        "An inventory table cell is shorter than its measured wrapped content: " + cell.Text);
                }
            }
            Check(fixtureReport.Prepare(), "The provided DOCX report did not prepare.");
            using (var fixturePdf = new MemoryStream())
            {
                using var export = new PDFExport();
                fixtureReport.Export(export, fixturePdf);
                Check(fixturePdf.Length > 1000, "The provided DOCX produced an empty PDF report.");
            }
            if (isInventoryTemplate)
            {
                var pdfText = ExportText(fixtureReport);
                var paginatedText = pdfText.Replace("\f", "\n");
                var displayedPageNumbers = System.Text.RegularExpressions.Regex.Matches(
                        paginatedText, @"(?m)^[ \t]*(\d+)[ \t]*\r?$")
                    .Cast<System.Text.RegularExpressions.Match>()
                    .Select(match => int.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture))
                    .ToArray();
                Check(pdfText.IndexOf("245", StringComparison.Ordinal) < 0 &&
                      pdfText.IndexOf("[Page#]", StringComparison.Ordinal) < 0 &&
                      displayedPageNumbers.SequenceEqual(Enumerable.Range(1, fixtureReport.PreparedPages.Count)),
                    "The DOCX footer must display each current page number rather than the stale cached value.");
            }
            using (var fixtureImage = new MemoryStream())
            {
                using var export = new ImageExport { ImageFormat = ImageExportFormat.Png };
                fixtureReport.Export(export, fixtureImage);
                fixtureImage.Position = 0;
                using var image = new Bitmap(fixtureImage);
                var scaleX = image.Width / (fixturePage.PaperWidth * FastReport.Utils.Units.Millimeters);
                var scaleY = scaleX;
                var firstTable = fixtureTables[0];
                var borderX = (fixturePage.LeftMargin * FastReport.Utils.Units.Millimeters +
                    firstTable.Left + firstTable.Width / 2) * scaleX;
                var borderY = (fixturePage.TopMargin * FastReport.Utils.Units.Millimeters +
                    firstTable.Top) * scaleY;
                Check(HasDarkPixelNear(image, borderX, borderY),
                    "The rendered DOCX table is missing its visible top border.");
            }
            Check(fixtureReport.PreparedPages.Count >= 1, "The provided DOCX report has no prepared pages.");
            using var fixtureFrx = new MemoryStream();
            fixtureReport.Save(fixtureFrx);
            fixtureFrx.Position = 0;
            using var fixtureReloaded = new Report();
            fixtureReloaded.Load(fixtureFrx);
            var reloadedPage = (ReportPage)fixtureReloaded.Pages[0];
            Check(fixtureReloaded.AllObjects.OfType<TextObject>().Count() == fixtureTexts.Length &&
                  fixtureReloaded.AllObjects.OfType<TableObject>().Count() == fixtureTables.Length &&
                  (!isRegistrationTemplate ||
                   fixtureReloaded.AllObjects.OfType<TextObject>()
                       .Count(textObject => textObject.Text.Contains("Рабочее место:")) == 1) &&
                  fixtureReloaded.AllObjects.OfType<ReportComponentBase>().All(component =>
                      IsGridMultiple(component.Top, geometryGrid) &&
                      IsGridMultiple(component.Left, geometryGrid) &&
                      IsGridMultiple(component.Height, geometryGrid) &&
                      IsGridMultiple(component.Width, geometryGrid)) &&
                  !fixtureReloaded.AllObjects.OfType<ChildBand>().Any() &&
                  fixtureReloaded.AllObjects.OfType<DataBand>().Count() == 1 &&
                  fixtureReloaded.AllObjects.OfType<DataBand>().Single().DataSource == null &&
                  !fixtureReloaded.AllObjects.OfType<ReportTitleBand>().Any() &&
                  reloadedPage.Landscape == fixturePage.Landscape &&
                  Math.Abs(reloadedPage.PaperWidth - fixturePage.PaperWidth) < 0.1f &&
                  Math.Abs(reloadedPage.PaperHeight - fixturePage.PaperHeight) < 0.1f &&
                  (!isInventoryTemplate || reloadedPage.PageFooter?.Objects.OfType<TextObject>()
                      .Any(textObject => textObject.Text.Contains("[Page#]") && textObject.AllowExpressions) == true),
                "The imported template's objects, grid geometry or single data band layout changed after FRX round trip.");
            Console.WriteLine($"Fixture: {Path.GetFileName(fixture)}; text objects={fixtureTexts.Length}; paragraph objects={fixtureParagraphs.Length}; tables={fixtureTables.Length}; pages={fixtureReport.PreparedPages.Count}");
        }
        foreach (var frxFixture in args.Where(path => path.EndsWith(".frx", StringComparison.OrdinalIgnoreCase)))
        {
            using var previous = new Report();
            previous.Load(frxFixture);
            var previousTexts = previous.AllObjects.OfType<TextObject>().ToArray();
            Check(previousTexts.Length > 0 && previous.AllObjects.OfType<ChildBand>().Any() &&
                  !previous.AllObjects.OfType<TableObject>().Any(),
                "The provided FRX no longer reproduces the prior child-band/text-cell layout.");
            Console.WriteLine($"Previous FRX reproduced: {previousTexts.Length} text objects; child bands={previous.AllObjects.OfType<ChildBand>().Count()}.");
        }
        Console.WriteLine("All smoke tests passed. Pages: " + longReport.PreparedPages.Count);
    }
}
