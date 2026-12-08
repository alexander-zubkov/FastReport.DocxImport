using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace FastReport.DocxImport;

internal abstract class DocxBlock
{
}

internal sealed class DocxDocument
{
    public IReadOnlyList<DocxBlock> Blocks { get; set; } = Array.Empty<DocxBlock>();
    public IReadOnlyList<DocxBlock> HeaderBlocks { get; set; } = Array.Empty<DocxBlock>();
    public IReadOnlyList<DocxBlock> FooterBlocks { get; set; } = Array.Empty<DocxBlock>();
    public DocxPageLayout PageLayout { get; set; } = new();
}

internal sealed class DocxPageLayout
{
    public float? WidthMillimeters { get; set; }
    public float? HeightMillimeters { get; set; }
    public bool? Landscape { get; set; }
    public float? LeftMarginMillimeters { get; set; }
    public float? RightMarginMillimeters { get; set; }
    public float? TopMarginMillimeters { get; set; }
    public float? BottomMarginMillimeters { get; set; }
}

internal sealed class DocxParagraph : DocxBlock
{
    public List<DocxInlineRun> Runs { get; set; } = new();
    public string Text => string.Concat(Runs.Select(run => run.Text));
    public bool AllowExpressions { get; set; }
    public HorzAlign Alignment { get; set; }
    public float Indent { get; set; }
    public float SpacingBefore { get; set; }
    public float SpacingAfter { get; set; }
    public float EmptyLineHeight { get; set; }
    public string? FontName { get; set; }
    public float FontSize { get; set; } = 10;
    public System.Drawing.FontStyle FontStyle { get; set; }
    public TextRenderType TextRenderType { get; set; }
    public DocxTableBorders? Borders { get; set; }
}

internal sealed class DocxInlineRun
{
    public string Text { get; set; } = "";
    public bool DynamicField { get; set; }
    public string? CachedFieldText { get; set; }
    public byte[]? ImageData { get; set; }
    public float ImageWidth { get; set; }
    public float ImageHeight { get; set; }
    public string? FontName { get; set; }
    public float FontSize { get; set; } = 10;
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public bool Underline { get; set; }
    public bool Strike { get; set; }
    public string? VerticalAlignment { get; set; }
}

internal sealed class DocxSpacer : DocxBlock
{
    public float Height { get; set; }
}

internal sealed class DocxImage : DocxBlock
{
    public byte[] Data { get; set; } = Array.Empty<byte>();
    public float Width { get; set; }
    public float Height { get; set; }
    public float Indent { get; set; }
    public HorzAlign Alignment { get; set; }
}

internal sealed class DocxTable : DocxBlock
{
    public float[] ColumnWidths { get; set; } = Array.Empty<float>();
    public float Indent { get; set; }
    public List<float> RowHeights { get; } = new();
    public List<List<DocxTableCell>> Rows { get; } = new();
    public DocxTableBorders Borders { get; set; } = new();
}

internal sealed class DocxTableCell
{
    public int GridStart { get; set; }
    public int ColumnSpan { get; set; } = 1;
    public int RowSpan { get; set; } = 1;
    public List<DocxInlineRun> Runs { get; set; } = new();
    public string Text => string.Concat(Runs.Select(run => run.Text));
    public bool AllowExpressions { get; set; }
    public HorzAlign Alignment { get; set; }
    public string? FontName { get; set; }
    public float FontSize { get; set; } = 10;
    public System.Drawing.FontStyle FontStyle { get; set; }
    public TextRenderType TextRenderType { get; set; }
    public bool IsContinuation { get; set; }
    public DocxTableCell? Origin { get; set; }
    public DocxTableBorders Borders { get; set; } = new();
}

internal sealed class DocxTableBorders
{
    public DocxBorderSide? Top { get; set; }
    public DocxBorderSide? Bottom { get; set; }
    public DocxBorderSide? Left { get; set; }
    public DocxBorderSide? Right { get; set; }
    public DocxBorderSide? InsideH { get; set; }
    public DocxBorderSide? InsideV { get; set; }
}

internal sealed class DocxBorderSide
{
    public bool Enabled { get; set; }
    public float Width { get; set; }
    public System.Drawing.Color Color { get; set; }
}

internal static class DocxTextReader
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    private static readonly XNamespace Vml = "urn:schemas-microsoft-com:vml";
    private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace PkgRel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const long MaxXmlBytes = 32 * 1024 * 1024;
    private const long MaxImageBytes = 16 * 1024 * 1024;
    private const float PixelsPerTwip = 1f / 15;

    public static DocxDocument Read(Stream input)
    {
        if (!input.CanRead || !input.CanSeek)
            throw new ArgumentException("The DOCX stream must be readable and seekable.", nameof(input));

        using var archive = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true);
        var entry = archive.GetEntry("word/document.xml")
            ?? throw new InvalidDataException("DOCX does not contain word/document.xml.");
        if (entry.Length > MaxXmlBytes)
            throw new InvalidDataException("DOCX document.xml exceeds the 32 MiB limit.");
        using var stream = entry.Open();
        var document = LoadXml(stream);
        var body = document.Root?.Element(W + "body")
            ?? throw new InvalidDataException("DOCX has no supported WordprocessingML body.");
        var styles = LoadXmlEntry(archive, "word/styles.xml");
        var theme = LoadXmlEntry(archive, "word/theme/theme1.xml");
        var numberingRoot = LoadXmlEntry(archive, "word/numbering.xml")?.Root;
        var numbering = DocxNumbering.Read(numberingRoot);
        var formatting = new DocxFormatting(styles?.Root, theme?.Root, archive, "word/document.xml", numbering);
        var section = body.Descendants(W + "sectPr").FirstOrDefault();
        var relationships = ReadRelationships(archive, "word/document.xml");
        var headerPath = ResolveSectionPart(section, "headerReference", relationships);
        var footerPath = ResolveSectionPart(section, "footerReference", relationships);
        var header = ReadRelatedBlocks(archive, headerPath, styles?.Root, theme?.Root, numberingRoot);
        var footer = ReadRelatedBlocks(archive, footerPath, styles?.Root, theme?.Root, numberingRoot);
        return new DocxDocument
        {
            Blocks = ReadBlocks(body, formatting),
            HeaderBlocks = header,
            FooterBlocks = footer,
            PageLayout = ReadPageLayout(body)
        };
    }

    private static IReadOnlyList<DocxBlock> ReadRelatedBlocks(
        ZipArchive archive, string? partPath, XElement? styles, XElement? theme, XElement? numberingRoot)
    {
        if (partPath == null) return Array.Empty<DocxBlock>();
        var entry = archive.GetEntry(partPath);
        if (entry == null) return Array.Empty<DocxBlock>();
        if (entry.Length > MaxXmlBytes)
            throw new InvalidDataException($"DOCX {partPath} exceeds the 32 MiB limit.");
        using var stream = entry.Open();
        var document = LoadXml(stream);
        var root = document.Root;
        if (root == null) return Array.Empty<DocxBlock>();
        var formatting = new DocxFormatting(styles, theme, archive, partPath, DocxNumbering.Read(numberingRoot));
        return ReadBlocks(root, formatting);
    }

    private static string? ResolveSectionPart(
        XElement? section, string referenceName, IReadOnlyDictionary<string, string> relationships)
    {
        var references = section?.Elements(W + referenceName).ToArray() ?? Array.Empty<XElement>();
        var reference = references.FirstOrDefault(item =>
                (string?)item.Attribute(W + "type") == "default") ??
            references.FirstOrDefault();
        var relationshipId = (string?)reference?.Attribute(R + "id");
        return relationshipId != null && relationships.TryGetValue(relationshipId, out var path) ? path : null;
    }

    private static Dictionary<string, string> ReadRelationships(ZipArchive archive, string partPath)
    {
        var directory = partPath.Substring(0, partPath.LastIndexOf('/') + 1);
        var relationshipPath = directory + "_rels/" + partPath.Substring(directory.Length) + ".rels";
        var entry = archive.GetEntry(relationshipPath);
        if (entry == null) return new Dictionary<string, string>(StringComparer.Ordinal);
        if (entry.Length > MaxXmlBytes)
            throw new InvalidDataException($"DOCX {relationshipPath} exceeds the 32 MiB limit.");
        using var stream = entry.Open();
        var relationships = LoadXml(stream).Root?.Elements(PkgRel + "Relationship");
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        if (relationships == null) return result;
        foreach (var relationship in relationships)
        {
            if ((string?)relationship.Attribute("TargetMode") == "External") continue;
            var id = (string?)relationship.Attribute("Id");
            var target = (string?)relationship.Attribute("Target");
            if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(target)) continue;
            var normalized = target!.Replace('\\', '/');
            normalized = Uri.UnescapeDataString(normalized);
            var path = normalized.StartsWith("/", StringComparison.Ordinal)
                ? normalized.TrimStart('/')
                : directory + normalized;
            var segments = new List<string>();
            foreach (var segment in path.Split('/'))
            {
                if (segment == "..")
                {
                    if (segments.Count == 0) throw new InvalidDataException("DOCX relationship escapes package root.");
                    segments.RemoveAt(segments.Count - 1);
                }
                else if (segment.Length > 0 && segment != ".") segments.Add(segment);
            }
            result[id!] = string.Join("/", segments);
        }
        return result;
    }

    private static XDocument LoadXml(Stream stream)
    {
        using var reader = XmlReader.Create(stream, new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = MaxXmlBytes
        });
        return XDocument.Load(reader);
    }

    private static XDocument? LoadXmlEntry(ZipArchive archive, string name)
    {
        var entry = archive.GetEntry(name);
        if (entry == null) return null;
        if (entry.Length > MaxXmlBytes)
            throw new InvalidDataException($"DOCX {name} exceeds the 32 MiB limit.");
        using var stream = entry.Open();
        return LoadXml(stream);
    }

    private static DocxPageLayout ReadPageLayout(XElement body)
    {
        var section = body.Descendants(W + "sectPr").FirstOrDefault();
        var pageSize = section?.Element(W + "pgSz");
        var margins = section?.Element(W + "pgMar");
        var width = ToMillimeters(pageSize?.Attribute(W + "w"));
        var height = ToMillimeters(pageSize?.Attribute(W + "h"));
        var orientation = (string?)pageSize?.Attribute(W + "orient");
        return new DocxPageLayout
        {
            WidthMillimeters = width,
            HeightMillimeters = height,
            Landscape = orientation switch
            {
                "landscape" => true,
                "portrait" => false,
                _ when width.HasValue && height.HasValue => width.Value > height.Value,
                _ => null
            },
            LeftMarginMillimeters = ToMillimeters(margins?.Attribute(W + "left")),
            RightMarginMillimeters = ToMillimeters(margins?.Attribute(W + "right")),
            TopMarginMillimeters = ToMillimeters(margins?.Attribute(W + "top")),
            BottomMarginMillimeters = ToMillimeters(margins?.Attribute(W + "bottom"))
        };
    }

    private static float? ToMillimeters(XAttribute? attribute)
    {
        if (attribute == null) return null;
        var twips = ParseTwips(attribute.Value);
        return Math.Max(0, twips) * 25.4f / 1440f;
    }

    private static List<DocxBlock> ReadBlocks(XElement parent, DocxFormatting formatting)
    {
        var blocks = new List<DocxBlock>();
        foreach (var element in parent.Elements())
        {
            if (element.Name == W + "p")
            {
                var paragraph = ReadParagraph(element, formatting);
                var paragraphBlocks = SplitImages(paragraph);
                if (paragraphBlocks.Count > 0) blocks.AddRange(paragraphBlocks);
                else
                    blocks.Add(new DocxSpacer
                    {
                        Height = paragraph.SpacingBefore + paragraph.EmptyLineHeight + paragraph.SpacingAfter
                    });
            }
            else if (element.Name == W + "tbl")
                blocks.Add(ReadTable(element, formatting));
            else if (element.Name == W + "sdt")
            {
                var content = element.Element(W + "sdtContent");
                if (content != null) blocks.AddRange(ReadBlocks(content, formatting));
            }
        }
        return blocks;
    }

    private static List<DocxBlock> SplitImages(DocxParagraph paragraph)
    {
        var result = new List<DocxBlock>();
        var textRuns = new List<DocxInlineRun>();
        foreach (var run in paragraph.Runs)
        {
            if (run.ImageData == null)
            {
                textRuns.Add(run);
                continue;
            }

            if (textRuns.Any(item => item.Text.Length > 0))
                result.Add(CopyParagraph(paragraph, textRuns));
            textRuns = new List<DocxInlineRun>();
            result.Add(new DocxImage
            {
                Data = run.ImageData,
                Width = run.ImageWidth,
                Height = run.ImageHeight,
                Indent = paragraph.Indent,
                Alignment = paragraph.Alignment
            });
        }
        if (textRuns.Any(item => item.Text.Length > 0))
            result.Add(CopyParagraph(paragraph, textRuns));
        return result;
    }

    private static DocxParagraph CopyParagraph(DocxParagraph paragraph, List<DocxInlineRun> runs) => new()
    {
        Runs = runs,
        Alignment = paragraph.Alignment,
        Indent = paragraph.Indent,
        SpacingBefore = paragraph.SpacingBefore,
        SpacingAfter = paragraph.SpacingAfter,
        EmptyLineHeight = paragraph.EmptyLineHeight,
        FontName = paragraph.FontName,
        FontSize = paragraph.FontSize,
        FontStyle = RequiresHtmlParagraph(runs) ? System.Drawing.FontStyle.Regular : GetFontStyle(runs.FirstOrDefault()),
        TextRenderType = RequiresHtmlParagraph(runs) ? TextRenderType.HtmlParagraph : TextRenderType.Default,
        AllowExpressions = HasOnlyDynamicFieldText(runs),
        Borders = paragraph.Borders
    };

    private static DocxParagraph ReadParagraph(
        XElement paragraph, DocxFormatting formatting, bool includeTextBoxes = true)
    {
        var formattingParagraph = paragraph;
        var firstRun = paragraph.Descendants(W + "r")
            .FirstOrDefault(run => !run.Ancestors(W + "txbxContent").Any() && HasInlineContent(run));
        if (firstRun == null && includeTextBoxes)
        {
            formattingParagraph = FindTextBoxParagraph(paragraph) ?? paragraph;
            firstRun = formattingParagraph.Descendants(W + "r").FirstOrDefault(HasInlineContent);
        }

        var paragraphStyle = formatting.GetParagraphProperties(formattingParagraph);
        var alignment = formatting.GetValue(paragraphStyle, "jc");
        var left = ParseTwips(formatting.GetAttribute(paragraphStyle, "ind", "left"));
        var hanging = ParseTwips(formatting.GetAttribute(paragraphStyle, "ind", "hanging"));
        var firstLine = ParseTwips(formatting.GetAttribute(paragraphStyle, "ind", "firstLine"));
        var spacingLine = formatting.GetAttribute(paragraphStyle, "spacing", "line");
        var spacingRule = formatting.GetAttribute(paragraphStyle, "spacing", "lineRule");
        var resolvedRun = firstRun == null
            ? formatting.ResolveRun(formattingParagraph, null)
            : formatting.ResolveRun(formattingParagraph, firstRun);
        var runs = ReadInline(paragraph, formatting, new HashSet<string>(StringComparer.Ordinal));
        var listMarker = formatting.Numbering.GetMarker(paragraph, paragraphStyle);
        if (listMarker != null)
        {
            var markerStyle = runs.FirstOrDefault(run => run.Text.Length > 0);
            runs.Insert(0, new DocxInlineRun
            {
                Text = listMarker + "\t",
                FontName = markerStyle?.FontName ?? resolvedRun.FontName,
                FontSize = markerStyle?.FontSize ?? resolvedRun.FontSize,
                Bold = markerStyle?.Bold ?? false,
                Italic = markerStyle?.Italic ?? false,
                Underline = markerStyle?.Underline ?? false,
                Strike = markerStyle?.Strike ?? false
            });
        }
        ResolveDynamicFields(runs);
        var inlineFormatting = RequiresHtmlParagraph(runs);
        var baseRun = runs.FirstOrDefault(run => !string.IsNullOrWhiteSpace(run.Text)) ??
            runs.FirstOrDefault(run => run.Text.Length > 0);
        var paragraphBorders = ReadBorders(formatting.GetParagraphProperties(formattingParagraph)
            .Select(properties => properties.Element(W + "pBdr"))
            .LastOrDefault(properties => properties != null));
        var textBoxBorders = ReadTextBoxBorders(paragraph);
        return new DocxParagraph
        {
            Runs = runs,
            Alignment = alignment switch
            {
                "center" => HorzAlign.Center,
                "right" or "end" => HorzAlign.Right,
                "both" or "distribute" => HorzAlign.Justify,
                _ => HorzAlign.Left
            },
            Indent = Math.Max(Math.Max(0, (left + firstLine - hanging) * PixelsPerTwip),
                formatting.Numbering.GetIndent(formattingParagraph, paragraphStyle)),
            SpacingBefore = Math.Max(0, ParseTwips(formatting.GetAttribute(paragraphStyle, "spacing", "before")) * PixelsPerTwip),
            SpacingAfter = Math.Max(0, ParseTwips(formatting.GetAttribute(paragraphStyle, "spacing", "after")) * PixelsPerTwip),
            EmptyLineHeight = CalculateEmptyLineHeight(spacingLine, spacingRule, resolvedRun.FontSize),
            FontName = baseRun?.FontName ?? resolvedRun.FontName,
            FontSize = baseRun?.FontSize ?? resolvedRun.FontSize,
            FontStyle = inlineFormatting ? System.Drawing.FontStyle.Regular : GetFontStyle(baseRun),
            TextRenderType = inlineFormatting ? TextRenderType.HtmlParagraph : TextRenderType.Default,
            AllowExpressions = HasOnlyDynamicFieldText(runs),
            Borders = textBoxBorders ?? (paragraphBorders.Top != null || paragraphBorders.Bottom != null ||
                paragraphBorders.Left != null || paragraphBorders.Right != null ? paragraphBorders : null)
        };
    }

    private static float CalculateEmptyLineHeight(string? line, string? lineRule, float fontSize)
    {
        var value = ParseTwips(line);
        if (string.Equals(lineRule, "exact", StringComparison.OrdinalIgnoreCase))
            return Math.Max(0, value * PixelsPerTwip);
        if (string.Equals(lineRule, "atLeast", StringComparison.OrdinalIgnoreCase))
            return Math.Max(18, value * PixelsPerTwip);

        var multiplier = value > 0 ? value / 240f : 1f;
        var fontLineHeight = fontSize * 96f / 72f * multiplier + 4;
        return Math.Max(18, fontLineHeight);
    }

    private static List<DocxInlineRun> ReadInline(
        XElement parent, DocxFormatting formatting, HashSet<string> emittedTextBoxes, FieldState? fieldState = null)
    {
        fieldState ??= new FieldState();
        var output = new List<DocxInlineRun>();
        foreach (var element in parent.Elements())
        {
            if (element.Name == W + "r")
            {
                var paragraph = element.AncestorsAndSelf().FirstOrDefault(ancestor => ancestor.Name == W + "p");
                ReadRun(element, paragraph ?? parent, formatting, emittedTextBoxes, output, fieldState);
            }
            else if (element.Name == W + "fldSimple")
                output.Add(ReadSimpleField(element, formatting));
            else if (element.Name == W + "hyperlink" || element.Name == W + "ins" ||
                     element.Name == W + "sdtContent" || element.Name == W + "sdt" ||
                     element.Name == W + "smartTag")
                output.AddRange(ReadInline(element, formatting, emittedTextBoxes, fieldState));
            else if (element.DescendantsAndSelf(W + "txbxContent").Any())
                output.AddRange(ReadTextBoxes(element, formatting, emittedTextBoxes));
        }
        return output;
    }

    private static string? GetDynamicFieldText(string instruction)
    {
        var token = instruction.Trim().Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)
            .FirstOrDefault();
        return token?.ToUpperInvariant() switch
        {
            "PAGE" => "[Page#]",
            "NUMPAGES" => "[TotalPages]",
            _ => null
        };
    }

    private static DocxInlineRun ReadSimpleField(XElement field, DocxFormatting formatting)
    {
        var dynamicText = GetDynamicFieldText((string?)field.Attribute(W + "instr") ?? "");
        var cachedText = string.Concat(field.Descendants(W + "t").Select(text => text.Value));
        var paragraph = field.Ancestors(W + "p").First();
        var resultRun = field.Descendants(W + "r").FirstOrDefault(HasInlineContent);
        var result = CreateFormattedRun(formatting.ResolveRun(paragraph, resultRun), dynamicText ?? cachedText);
        result.CachedFieldText = cachedText;
        result.DynamicField = dynamicText != null;
        return result;
    }

    private static void ResolveDynamicFields(List<DocxInlineRun> runs)
    {
        var dynamicRuns = runs.Where(run => run.DynamicField && run.Text.Length > 0).ToArray();
        if (dynamicRuns.Length == 0) return;
        if (runs.Where(run => run.Text.Length > 0 && !string.IsNullOrWhiteSpace(run.Text))
            .All(run => run.DynamicField)) return;
        foreach (var run in dynamicRuns)
        {
            run.Text = run.CachedFieldText ?? "";
            run.DynamicField = false;
        }
    }

    private static bool HasOnlyDynamicFieldText(IReadOnlyCollection<DocxInlineRun> runs) =>
        runs.Any(run => run.DynamicField && run.Text.Length > 0) &&
        runs.Where(run => run.Text.Length > 0 && !string.IsNullOrWhiteSpace(run.Text))
            .All(run => run.DynamicField);

    private sealed class FieldState
    {
        public bool InInstruction { get; set; }
        public bool InResult { get; set; }
        public StringBuilder Instruction { get; } = new();
        public StringBuilder CachedResult { get; } = new();
        public XElement? BeginRun { get; set; }
        public XElement? ResultRun { get; set; }
    }

    private static XElement? FindTextBoxParagraph(XElement paragraph) =>
        paragraph.Descendants(W + "txbxContent")
            .SelectMany(box => box.Descendants(W + "p"))
            .FirstOrDefault(textBoxParagraph =>
                textBoxParagraph.Descendants(W + "r").Any(HasInlineContent));

    private static List<DocxInlineRun> ReadTextBoxes(
        XElement source, DocxFormatting formatting, HashSet<string> emittedTextBoxes)
    {
        var output = new List<DocxInlineRun>();
        foreach (var textBox in source.DescendantsAndSelf(W + "txbxContent"))
        {
            var paragraphs = textBox.Elements(W + "p")
                .Select(paragraph => ReadInline(paragraph, formatting, emittedTextBoxes))
                .Where(runs => runs.Any(run => run.Text.Length > 0))
                .ToArray();
            if (paragraphs.Length == 0) continue;

            var key = string.Concat(textBox.Descendants(W + "t").Select(element => element.Value));
            if (!emittedTextBoxes.Add(key)) continue;
            foreach (var paragraphRuns in paragraphs)
            {
                if (output.Count > 0)
                    AppendLineBreak(output, paragraphRuns.FirstOrDefault());
                output.AddRange(paragraphRuns);
            }
        }
        return output;
    }

    private static DocxTable ReadTable(XElement table, DocxFormatting formatting)
    {
        var properties = table.Element(W + "tblPr");
        var grid = table.Element(W + "tblGrid")?.Elements(W + "gridCol")
            .Select(column => ParseTwips((string?)column.Attribute(W + "w")) * PixelsPerTwip)
            .ToArray() ?? Array.Empty<float>();
        var result = new DocxTable
        {
            ColumnWidths = grid,
            Indent = ParseTwips((string?)properties?.Element(W + "tblInd")?.Attribute(W + "w")) * PixelsPerTwip,
            Borders = formatting.ResolveTableBorders(table, false)
        };

        var activeMerges = new Dictionary<(int Start, int Span), DocxTableCell>();
        foreach (var row in table.Elements(W + "tr"))
        {
            var rowProperties = row.Element(W + "trPr");
            var rowHeightElement = rowProperties?.Element(W + "trHeight");
            var rowHeight = ParseTwips((string?)rowHeightElement?.Attribute(W + "val")) * PixelsPerTwip;
            if ((string?)rowHeightElement?.Attribute(W + "hRule") == "exact")
                rowHeight = Math.Max(1, rowHeight);
            else
                rowHeight = Math.Max(18, rowHeight);
            result.RowHeights.Add(rowHeight);

            var cells = new List<DocxTableCell>();
            var nextMerges = new Dictionary<(int Start, int Span), DocxTableCell>();
            var column = Math.Max(0, ParseInt((string?)rowProperties?.Element(W + "gridBefore")?.Attribute(W + "val")));
            foreach (var cellElement in row.Elements(W + "tc"))
            {
                var cellProperties = cellElement.Element(W + "tcPr");
                var span = Math.Max(1, ParseInt((string?)cellProperties?.Element(W + "gridSpan")?.Attribute(W + "val")));
                var start = column;
                column += span;
                var merge = cellProperties?.Element(W + "vMerge");
                var mergeValue = (string?)merge?.Attribute(W + "val");
                var key = (start, span);
                var parsedCellParagraphs = cellElement.Elements(W + "p")
                    .Select(paragraph => ReadParagraph(paragraph, formatting))
                    .ToArray();
                if (parsedCellParagraphs.SelectMany(paragraph => paragraph.Runs).Any(run => run.ImageData != null))
                    System.Diagnostics.Trace.TraceWarning("DOCX image inside a table cell was skipped.");
                var cellParagraphs = parsedCellParagraphs.Where(paragraph => paragraph.Text.Length > 0).ToArray();
                var runs = JoinParagraphRuns(cellParagraphs);
                var cellBorders = formatting.ResolveTableBorders(table, true, cellProperties);
                var cellParagraph = cellParagraphs.FirstOrDefault();

                if (merge != null && mergeValue != "restart" && activeMerges.TryGetValue(key, out var origin))
                {
                    if (runs.Any(run => run.Text.Length > 0))
                    {
                        AppendRunsWithLineBreak(origin.Runs, runs);
                        var inlineFormatting = RequiresHtmlParagraph(origin.Runs);
                        origin.TextRenderType = inlineFormatting ?
                            TextRenderType.HtmlParagraph : TextRenderType.Default;
                        origin.FontStyle = inlineFormatting ?
                            System.Drawing.FontStyle.Regular : GetFontStyle(origin.Runs.FirstOrDefault());
                    }
                    origin.RowSpan++;
                    cells.Add(new DocxTableCell
                    {
                        GridStart = start,
                        ColumnSpan = span,
                        Runs = new(),
                        Alignment = cellParagraph?.Alignment ?? HorzAlign.Left,
                        FontName = cellParagraph?.FontName,
                        FontSize = cellParagraph?.FontSize ?? 10,
                        IsContinuation = true,
                        Origin = origin,
                        Borders = cellBorders
                    });
                    nextMerges[key] = origin;
                }
                else
                {
                    var item = new DocxTableCell
                    {
                        GridStart = start,
                        ColumnSpan = span,
                        Runs = runs,
                        Alignment = cellParagraph?.Alignment ?? HorzAlign.Left,
                        FontName = cellParagraph?.FontName,
                        FontSize = cellParagraph?.FontSize ?? 10,
                        FontStyle = RequiresHtmlParagraph(runs) ? System.Drawing.FontStyle.Regular :
                            GetFontStyle(runs.FirstOrDefault()),
                        TextRenderType = RequiresHtmlParagraph(runs) ?
                            TextRenderType.HtmlParagraph : TextRenderType.Default,
                        AllowExpressions = HasOnlyDynamicFieldText(runs),
                        Borders = cellBorders
                    };
                    cells.Add(item);
                    if (merge != null) nextMerges[key] = item;
                }
            }
            result.Rows.Add(cells);
            activeMerges = nextMerges;
        }

        var columnCount = Math.Max(result.ColumnWidths.Length,
            result.Rows.SelectMany(row => row).Select(cell => cell.GridStart + cell.ColumnSpan).DefaultIfEmpty(1).Max());
        if (result.ColumnWidths.Length == 0)
        {
            result.ColumnWidths = new float[columnCount];
        }
        else if (result.ColumnWidths.Length != columnCount)
        {
            var widths = new float[columnCount];
            Array.Copy(result.ColumnWidths, widths, Math.Min(result.ColumnWidths.Length, columnCount));
            var known = widths.Where(width => width > 0).ToArray();
            var fallback = known.Length > 0 ? known.Average() : 1f;
            for (var i = 0; i < widths.Length; i++)
                if (widths[i] <= 0) widths[i] = fallback;
            result.ColumnWidths = widths;
        }
        return result;
    }

    private static DocxTableBorders ReadBorders(XElement? element)
    {
        return new DocxTableBorders
        {
            Top = ReadBorder(element?.Element(W + "top")),
            Bottom = ReadBorder(element?.Element(W + "bottom")),
            Left = ReadBorder(element?.Element(W + "left") ?? element?.Element(W + "start")),
            Right = ReadBorder(element?.Element(W + "right") ?? element?.Element(W + "end")),
            InsideH = ReadBorder(element?.Element(W + "insideH")),
            InsideV = ReadBorder(element?.Element(W + "insideV"))
        };
    }

    private static void MergeBorders(DocxTableBorders target, DocxTableBorders source)
    {
        target.Top = source.Top ?? target.Top;
        target.Bottom = source.Bottom ?? target.Bottom;
        target.Left = source.Left ?? target.Left;
        target.Right = source.Right ?? target.Right;
        target.InsideH = source.InsideH ?? target.InsideH;
        target.InsideV = source.InsideV ?? target.InsideV;
    }

    private static DocxTableBorders? ReadTextBoxBorders(XElement paragraph)
    {
        var drawingShape = paragraph.Descendants(Wps + "wsp")
            .FirstOrDefault(shape => shape.Descendants(W + "txbxContent").Any());
        var drawingLine = drawingShape?.Element(Wps + "spPr")?.Element(A + "ln");
        if (drawingLine != null)
        {
            var noFill = drawingLine.Element(A + "noFill") != null;
            var width = ParseTwips((string?)drawingLine.Attribute("w")) / 9525f;
            var colorValue = (string?)drawingLine.Element(A + "solidFill")?
                .Element(A + "srgbClr")?.Attribute("val");
            return UniformBorders(new DocxBorderSide
            {
                Enabled = !noFill,
                Width = width > 0 ? width : 0.5f,
                Color = ParseColor(colorValue)
            });
        }

        var vmlShape = paragraph.Descendants(Vml + "shape")
            .FirstOrDefault(shape => shape.Descendants(W + "txbxContent").Any());
        if (vmlShape == null) return null;

        var stroke = vmlShape.Element(Vml + "stroke");
        var stroked = (string?)vmlShape.Attribute("stroked");
        var strokeEnabled = stroked == null ||
            !(string.Equals(stroked, "false", StringComparison.OrdinalIgnoreCase) ||
              string.Equals(stroked, "f", StringComparison.OrdinalIgnoreCase) ||
              string.Equals(stroked, "0", StringComparison.OrdinalIgnoreCase) ||
              string.Equals(stroked, "no", StringComparison.OrdinalIgnoreCase));
        var strokeWidth = (string?)stroke?.Attribute("weight") ??
            (string?)vmlShape.Attribute("strokeweight");
        var widthInPoints = ParseCssLength(strokeWidth);
        var color = (string?)stroke?.Attribute("color") ?? (string?)vmlShape.Attribute("strokecolor");
        return UniformBorders(new DocxBorderSide
        {
            Enabled = strokeEnabled,
            Width = widthInPoints > 0 ? widthInPoints * 96f / 72f : 0.5f,
            Color = ParseColor(color)
        });
    }

    private static DocxTableBorders UniformBorders(DocxBorderSide side) => new()
    {
        Top = side,
        Bottom = side,
        Left = side,
        Right = side
    };

    private static System.Drawing.Color ParseColor(string? value)
    {
        if (value != null && value.StartsWith("#", StringComparison.Ordinal)) value = value.Substring(1);
        if (value != null && value.Length == 6 &&
            uint.TryParse(value, System.Globalization.NumberStyles.HexNumber,
                System.Globalization.CultureInfo.InvariantCulture, out var rgb))
            return System.Drawing.Color.FromArgb(255, (int)(rgb >> 16), (int)(rgb >> 8 & 0xff), (int)(rgb & 0xff));
        return System.Drawing.Color.Black;
    }

    private static float ParseCssLength(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return 0;
        var numeric = new string(value!.TakeWhile(character =>
            char.IsDigit(character) || character == '.' || character == '-').ToArray());
        return float.TryParse(numeric, System.Globalization.NumberStyles.Float,
            System.Globalization.CultureInfo.InvariantCulture, out var result) ? result : 0;
    }

    private static List<DocxInlineRun> JoinParagraphRuns(IEnumerable<DocxParagraph> paragraphs)
    {
        var result = new List<DocxInlineRun>();
        foreach (var paragraph in paragraphs)
        {
            if (paragraph.Runs.Count == 0) continue;
            if (result.Count > 0) AppendLineBreak(result, paragraph.Runs[0]);
            result.AddRange(paragraph.Runs.Select(CloneRun));
        }
        return result;
    }

    private static void AppendRunsWithLineBreak(List<DocxInlineRun> target, List<DocxInlineRun> source)
    {
        if (source.Count == 0) return;
        if (target.Count > 0) AppendLineBreak(target, source[0]);
        target.AddRange(source.Select(CloneRun));
    }

    private static void AppendLineBreak(List<DocxInlineRun> target, DocxInlineRun? style)
    {
        target.Add(new DocxInlineRun
        {
            Text = "\n",
            FontName = style?.FontName,
            FontSize = style?.FontSize ?? 10,
            Bold = style?.Bold ?? false,
            Italic = style?.Italic ?? false,
            Underline = style?.Underline ?? false,
            Strike = style?.Strike ?? false,
            VerticalAlignment = style?.VerticalAlignment
        });
    }

    private static DocxInlineRun CloneRun(DocxInlineRun run) => new()
    {
        Text = run.Text,
        FontName = run.FontName,
        FontSize = run.FontSize,
        Bold = run.Bold,
        Italic = run.Italic,
        Underline = run.Underline,
        Strike = run.Strike,
        VerticalAlignment = run.VerticalAlignment,
        DynamicField = run.DynamicField,
        CachedFieldText = run.CachedFieldText
    };

    private static bool RequiresHtmlParagraph(IReadOnlyList<DocxInlineRun> runs)
    {
        var hasDynamicField = runs.Any(run => run.DynamicField);
        var content = runs.Where(run => run.Text.Length > 0 &&
            (!hasDynamicField || !string.IsNullOrWhiteSpace(run.Text))).ToArray();
        if (content.Any(run => run.VerticalAlignment == "superscript" || run.VerticalAlignment == "subscript"))
            return true;
        if (content.Length < 2) return false;
        var first = content[0];
        return content.Skip(1).Any(run =>
            !string.Equals(run.FontName, first.FontName, StringComparison.Ordinal) ||
            Math.Abs(run.FontSize - first.FontSize) > 0.01f ||
            run.Bold != first.Bold || run.Italic != first.Italic ||
            run.Underline != first.Underline || run.Strike != first.Strike ||
            run.VerticalAlignment != first.VerticalAlignment);
    }

    private static System.Drawing.FontStyle GetFontStyle(DocxInlineRun? run)
    {
        if (run == null) return System.Drawing.FontStyle.Regular;
        var style = System.Drawing.FontStyle.Regular;
        if (run.Bold) style |= System.Drawing.FontStyle.Bold;
        if (run.Italic) style |= System.Drawing.FontStyle.Italic;
        if (run.Underline) style |= System.Drawing.FontStyle.Underline;
        if (run.Strike) style |= System.Drawing.FontStyle.Strikeout;
        return style;
    }

    private static DocxBorderSide? ReadBorder(XElement? element)
    {
        if (element == null) return null;
        var value = (string?)element.Attribute(W + "val");
        var enabled = value != "nil" && value != "none";
        var colorValue = (string?)element.Attribute(W + "color");
        var color = System.Drawing.Color.Black;
        if (colorValue != null && colorValue.Length == 6 && colorValue != "auto" &&
            uint.TryParse(colorValue, System.Globalization.NumberStyles.HexNumber,
                System.Globalization.CultureInfo.InvariantCulture, out var rgb))
            color = System.Drawing.Color.FromArgb(255, (int)(rgb >> 16), (int)(rgb >> 8 & 0xff), (int)(rgb & 0xff));
        var size = ParseTwips((string?)element.Attribute(W + "sz"));
        var width = size > 0 ? size / 6f : 0.5f;
        return new DocxBorderSide { Enabled = enabled, Width = width, Color = color };
    }

    private static void ReadRun(
        XElement run, XElement paragraph, DocxFormatting formatting,
        HashSet<string> emittedTextBoxes, List<DocxInlineRun> output, FieldState fieldState)
    {
        var text = new StringBuilder();
        foreach (var element in run.Elements())
        {
            if (element.Name == W + "fldChar")
            {
                var type = (string?)element.Attribute(W + "fldCharType");
                if (type == "begin")
                {
                    AppendRunText(text, run, paragraph, formatting, output);
                    fieldState.Instruction.Clear();
                    fieldState.CachedResult.Clear();
                    fieldState.BeginRun = run;
                    fieldState.ResultRun = null;
                    fieldState.InInstruction = true;
                    fieldState.InResult = false;
                }
                else if (type == "separate")
                {
                    fieldState.InInstruction = false;
                    fieldState.InResult = true;
                }
                else if (type == "end")
                {
                    fieldState.InInstruction = false;
                    fieldState.InResult = false;
                    AppendRunText(text, run, paragraph, formatting, output);
                    var dynamicText = GetDynamicFieldText(fieldState.Instruction.ToString());
                    var fieldRun = CreateFormattedRun(
                        formatting.ResolveRun(paragraph, fieldState.ResultRun ?? fieldState.BeginRun),
                        dynamicText ?? fieldState.CachedResult.ToString());
                    fieldRun.DynamicField = dynamicText != null;
                    fieldRun.CachedFieldText = fieldState.CachedResult.ToString();
                    output.Add(fieldRun);
                    fieldState.Instruction.Clear();
                    fieldState.CachedResult.Clear();
                    fieldState.BeginRun = null;
                    fieldState.ResultRun = null;
                }
            }
            else if (element.Name == W + "instrText" && fieldState.InInstruction)
                fieldState.Instruction.Append(element.Value);
            else if (element.Name == W + "t")
            {
                if (fieldState.InInstruction) continue;
                if (fieldState.InResult)
                {
                    fieldState.ResultRun ??= run;
                    fieldState.CachedResult.Append(element.Value);
                }
                else text.Append(element.Value);
            }
            else if (element.Name == W + "tab") text.Append('\t');
            else if (element.Name == W + "br" || element.Name == W + "cr") text.Append('\n');
            else if (element.Name == W + "noBreakHyphen") text.Append('\u2011');
            else if (element.Name == W + "softHyphen") text.Append('\u00ad');
            else if (element.DescendantsAndSelf(W + "txbxContent").Any())
            {
                AppendRunText(text, run, paragraph, formatting, output);
                output.AddRange(ReadTextBoxes(element, formatting, emittedTextBoxes));
            }
            else if (element.Descendants(A + "blip").Any() || element.Descendants(Vml + "imagedata").Any())
            {
                AppendRunText(text, run, paragraph, formatting, output);
                var image = formatting.ReadImage(element);
                if (image != null) output.Add(image);
            }
        }
        AppendRunText(text, run, paragraph, formatting, output);
    }

    private static void AppendRunText(
        StringBuilder text, XElement run, XElement paragraph, DocxFormatting formatting, List<DocxInlineRun> output)
    {
        if (text.Length == 0) return;
        output.Add(CreateFormattedRun(formatting.ResolveRun(paragraph, run), text.ToString()));
        text.Clear();
    }

    private static DocxInlineRun CreateFormattedRun(ResolvedRun properties, string text) =>
        new DocxInlineRun
        {
            Text = text,
            FontName = properties.FontName,
            FontSize = properties.FontSize,
            Bold = properties.Bold,
            Italic = properties.Italic,
            Underline = properties.Underline,
            Strike = properties.Strike,
            VerticalAlignment = properties.VerticalAlignment
        };

    private static bool HasInlineContent(XElement run)
    {
        return run.Elements().Any(element =>
            element.Name == W + "tab" || element.Name == W + "br" || element.Name == W + "cr" ||
            element.Name == W + "noBreakHyphen" || element.Name == W + "softHyphen" ||
            element.Name == W + "t" && element.Value.Length > 0);
    }

    private static int ParseInt(string? value) =>
        int.TryParse(value, System.Globalization.NumberStyles.Integer,
            System.Globalization.CultureInfo.InvariantCulture, out var result) ? result : 0;

    private static float ParseTwips(string? value) =>
        float.TryParse(value, System.Globalization.NumberStyles.Float,
            System.Globalization.CultureInfo.InvariantCulture, out var result) ? result : 0;

    private sealed class DocxNumbering
    {
        private readonly Dictionary<int, int> _abstractIds = new();
        private readonly Dictionary<(int AbstractId, int Level), NumberLevel> _levels = new();
        private readonly Dictionary<(int NumberId, int Level), int> _startOverrides = new();
        private readonly Dictionary<(int NumberId, int Level), NumberLevel> _levelOverrides = new();
        private readonly Dictionary<int, int[]> _counters = new();
        private readonly HashSet<(int NumberId, int Level)> _appliedOverrides = new();

        public static DocxNumbering Read(XElement? root)
        {
            var result = new DocxNumbering();
            if (root == null) return result;
            foreach (var abstractNumber in root.Elements(W + "abstractNum"))
            {
                var abstractId = ParseInt((string?)abstractNumber.Attribute(W + "abstractNumId"));
                foreach (var level in abstractNumber.Elements(W + "lvl"))
                {
                    var index = ParseInt((string?)level.Attribute(W + "ilvl"));
                    result._levels[(abstractId, index)] = ReadLevel(level, null);
                }
            }
            foreach (var number in root.Elements(W + "num"))
            {
                var numberId = ParseInt((string?)number.Attribute(W + "numId"));
                var abstractId = ParseInt((string?)number.Element(W + "abstractNumId")?.Attribute(W + "val"));
                result._abstractIds[numberId] = abstractId;
                foreach (var overrideLevel in number.Elements(W + "lvlOverride"))
                {
                    var level = ParseInt((string?)overrideLevel.Attribute(W + "ilvl"));
                    if (overrideLevel.Element(W + "lvl") is { } levelDefinition)
                    {
                        result._levels.TryGetValue((abstractId, level), out var baseLevel);
                        var resolved = ReadLevel(levelDefinition, baseLevel);
                        result._levelOverrides[(numberId, level)] = resolved;
                        result._startOverrides[(numberId, level)] = resolved.Start;
                    }
                    if (overrideLevel.Element(W + "startOverride") is { } startOverride)
                        result._startOverrides[(numberId, level)] =
                            Math.Max(1, ParseInt((string?)startOverride.Attribute(W + "val")));
                }
            }
            return result;
        }

        public string? GetMarker(XElement paragraph, IReadOnlyList<XElement>? inheritedProperties = null)
        {
            var numberProperties = paragraph.Element(W + "pPr")?.Element(W + "numPr") ??
                inheritedProperties?.Select(properties => properties.Element(W + "numPr"))
                    .LastOrDefault(properties => properties != null);
            if (numberProperties == null) return null;
            var numberId = ParseInt((string?)numberProperties.Element(W + "numId")?.Attribute(W + "val"));
            if (numberId == 0 || !_abstractIds.TryGetValue(numberId, out var abstractId)) return null;
            var levelIndex = Math.Max(0, Math.Min(8, ParseInt((string?)numberProperties.Element(W + "ilvl")?.Attribute(W + "val"))));
            var level = GetLevel(numberId, abstractId, levelIndex);
            if (level == null)
                return levelIndex == 0 ? "\u2022" : null;

            if (!_counters.TryGetValue(abstractId, out var counters))
                _counters[abstractId] = counters = new int[9];
            var overrideKey = (numberId, levelIndex);
            if (_startOverrides.TryGetValue(overrideKey, out var startOverride))
            {
                var firstUse = _appliedOverrides.Add(overrideKey);
                counters[levelIndex] = firstUse || counters[levelIndex] == 0
                    ? startOverride : counters[levelIndex] + 1;
            }
            else
                counters[levelIndex] = counters[levelIndex] == 0 ? level.Start : counters[levelIndex] + 1;
            for (var index = levelIndex + 1; index < counters.Length; index++) counters[index] = 0;

            var marker = level.Pattern;
            for (var index = 0; index <= levelIndex; index++)
            {
                var value = counters[index];
                var parentLevel = GetLevel(numberId, abstractId, index);
                if (value == 0 && parentLevel != null)
                    value = parentLevel.Start;
                var format = parentLevel?.Format ?? level.Format;
                marker = marker.Replace("%" + (index + 1), FormatNumber(value, format));
            }
            return marker;
        }

        public float GetIndent(XElement paragraph, IReadOnlyList<XElement>? inheritedProperties = null)
        {
            var numberProperties = paragraph.Element(W + "pPr")?.Element(W + "numPr") ??
                inheritedProperties?.Select(properties => properties.Element(W + "numPr"))
                    .LastOrDefault(properties => properties != null);
            if (numberProperties == null) return 0;
            var numberId = ParseInt((string?)numberProperties.Element(W + "numId")?.Attribute(W + "val"));
            if (!_abstractIds.TryGetValue(numberId, out var abstractId)) return 0;
            var levelIndex = Math.Max(0, Math.Min(8, ParseInt((string?)numberProperties.Element(W + "ilvl")?.Attribute(W + "val"))));
            var level = GetLevel(numberId, abstractId, levelIndex);
            return level != null ? Math.Max(0, level.Indent - level.Hanging) : 0;
        }

        private NumberLevel? GetLevel(int numberId, int abstractId, int level) =>
            _levelOverrides.TryGetValue((numberId, level), out var overridden) ? overridden :
            _levels.TryGetValue((abstractId, level), out var original) ? original : null;

        private static NumberLevel ReadLevel(XElement level, NumberLevel? inherited)
        {
            var properties = level.Element(W + "pPr");
            var start = (string?)level.Element(W + "start")?.Attribute(W + "val");
            var left = (string?)properties?.Element(W + "ind")?.Attribute(W + "left");
            var hanging = (string?)properties?.Element(W + "ind")?.Attribute(W + "hanging");
            return new NumberLevel
            {
                Format = (string?)level.Element(W + "numFmt")?.Attribute(W + "val") ?? inherited?.Format ?? "decimal",
                Pattern = (string?)level.Element(W + "lvlText")?.Attribute(W + "val") ?? inherited?.Pattern ?? "%1.",
                Start = start == null ? inherited?.Start ?? 1 : Math.Max(1, ParseInt(start)),
                Indent = left == null ? inherited?.Indent ?? 0 : ParseTwips(left) * PixelsPerTwip,
                Hanging = hanging == null ? inherited?.Hanging ?? 0 : ParseTwips(hanging) * PixelsPerTwip
            };
        }

        private static string FormatNumber(int value, string format) => format switch
        {
            "bullet" => "\u2022",
            "lowerLetter" => ToLetters(value, false),
            "upperLetter" => ToLetters(value, true),
            "lowerRoman" => ToRoman(value).ToLowerInvariant(),
            "upperRoman" => ToRoman(value),
            "decimalZero" => value.ToString("00", System.Globalization.CultureInfo.InvariantCulture),
            _ => value.ToString(System.Globalization.CultureInfo.InvariantCulture)
        };

        private static string ToLetters(int value, bool upper)
        {
            if (value <= 0) return value.ToString(System.Globalization.CultureInfo.InvariantCulture);
            var result = new StringBuilder();
            while (value > 0)
            {
                value--;
                result.Insert(0, (char)((upper ? 'A' : 'a') + value % 26));
                value /= 26;
            }
            return result.ToString();
        }

        private static string ToRoman(int value)
        {
            if (value <= 0 || value > 3999)
                return value.ToString(System.Globalization.CultureInfo.InvariantCulture);
            var values = new[] { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 };
            var numerals = new[] { "M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I" };
            var result = new StringBuilder();
            for (var index = 0; index < values.Length; index++)
                while (value >= values[index])
                {
                    result.Append(numerals[index]);
                    value -= values[index];
                }
            return result.ToString();
        }

        private sealed class NumberLevel
        {
            public string Format { get; set; } = "decimal";
            public string Pattern { get; set; } = "%1.";
            public int Start { get; set; } = 1;
            public float Indent { get; set; }
            public float Hanging { get; set; }
        }
    }

    private sealed class DocxFormatting
    {
        private readonly Dictionary<string, XElement> _styles = new(StringComparer.Ordinal);
        private readonly string? _majorLatinFont;
        private readonly string? _minorLatinFont;
        private readonly XElement? _defaultParagraphProperties;
        private readonly XElement? _defaultRunProperties;
        private readonly string? _defaultParagraphStyle;
        private readonly string? _defaultTableStyle;
        private readonly ZipArchive _archive;
        private readonly Dictionary<string, string> _relationships;
        public DocxNumbering Numbering { get; }

        public DocxFormatting(
            XElement? styles, XElement? theme, ZipArchive archive, string partPath, DocxNumbering numbering)
        {
            _archive = archive;
            _relationships = ReadRelationships(archive, partPath);
            Numbering = numbering;
            if (styles != null)
            {
                foreach (var style in styles.Elements(W + "style"))
                {
                    var id = (string?)style.Attribute(W + "styleId");
                    if (!string.IsNullOrEmpty(id)) _styles[id!] = style;
                }

                var defaults = styles.Element(W + "docDefaults");
                _defaultParagraphProperties = defaults?.Element(W + "pPrDefault")?.Element(W + "pPr");
                _defaultRunProperties = defaults?.Element(W + "rPrDefault")?.Element(W + "rPr");
                _defaultParagraphStyle = styles.Elements(W + "style")
                    .FirstOrDefault(style => (string?)style.Attribute(W + "type") == "paragraph" &&
                        IsTrue((string?)style.Attribute(W + "default")))
                    ?.Attribute(W + "styleId")?.Value;
                _defaultTableStyle = styles.Elements(W + "style")
                    .FirstOrDefault(style => (string?)style.Attribute(W + "type") == "table" &&
                        IsTrue((string?)style.Attribute(W + "default")))
                    ?.Attribute(W + "styleId")?.Value;
            }

            var scheme = theme?.Descendants(A + "fontScheme").FirstOrDefault();
            _majorLatinFont = (string?)scheme?.Element(A + "majorFont")?.Element(A + "latin")?.Attribute("typeface");
            _minorLatinFont = (string?)scheme?.Element(A + "minorFont")?.Element(A + "latin")?.Attribute("typeface");
        }

        public DocxInlineRun? ReadImage(XElement run)
        {
            var blip = run.Descendants(A + "blip").FirstOrDefault();
            var relationshipId = (string?)blip?.Attribute(R + "embed") ??
                (string?)run.Descendants(Vml + "imagedata").FirstOrDefault()?.Attribute(R + "id");
            if (relationshipId == null)
            {
                if (blip?.Attribute(R + "link") != null)
                    System.Diagnostics.Trace.TraceWarning("Externally linked DOCX image was skipped.");
                return null;
            }
            if (!_relationships.TryGetValue(relationshipId, out var path))
            {
                System.Diagnostics.Trace.TraceWarning($"DOCX image relationship '{relationshipId}' is missing or external; image skipped.");
                return null;
            }
            var entry = _archive.GetEntry(path);
            if (entry == null)
            {
                System.Diagnostics.Trace.TraceWarning($"DOCX image part '{path}' is missing; image skipped.");
                return null;
            }
            if (entry.Length > MaxImageBytes)
                throw new InvalidDataException($"DOCX image '{path}' exceeds the 16 MiB limit.");
            using var stream = entry.Open();
            using var data = new MemoryStream((int)entry.Length);
            stream.CopyTo(data);
            if (data.Length == 0) return null;

            var extent = run.Descendants(Wp + "extent").FirstOrDefault();
            var width = ParseTwips((string?)extent?.Attribute("cx")) / 9525f;
            var height = ParseTwips((string?)extent?.Attribute("cy")) / 9525f;
            using var imageStream = new MemoryStream(data.ToArray(), writable: false);
            try
            {
                using var image = System.Drawing.Image.FromStream(imageStream, useEmbeddedColorManagement: false, validateImageData: true);
                if (width <= 0 || height <= 0)
                {
                    width = image.Width;
                    height = image.Height;
                }
            }
            catch (ArgumentException)
            {
                System.Diagnostics.Trace.TraceWarning($"DOCX image '{path}' is invalid; image skipped.");
                return null;
            }
            catch (OutOfMemoryException)
            {
                // GDI+ reports invalid image formats as OutOfMemoryException.
                System.Diagnostics.Trace.TraceWarning($"DOCX image '{path}' could not be decoded; image skipped.");
                return null;
            }
            return new DocxInlineRun
            {
                ImageData = data.ToArray(),
                ImageWidth = width,
                ImageHeight = height
            };
        }

        public DocxTableBorders ResolveTableBorders(XElement table, bool cellBorders, XElement? cellProperties = null)
        {
            var tableProperties = table.Element(W + "tblPr");
            var styleId = (string?)tableProperties?.Element(W + "tblStyle")?.Attribute(W + "val") ?? _defaultTableStyle;
            var result = new DocxTableBorders();
            foreach (var style in GetStyleChain(styleId, "table"))
            {
                var styleProperties = style.Element(W + (cellBorders ? "tcPr" : "tblPr"));
                MergeBorders(result, ReadBorders(styleProperties?.Element(W + (cellBorders ? "tcBorders" : "tblBorders"))));
            }
            var directProperties = cellBorders ? cellProperties : tableProperties;
            MergeBorders(result, ReadBorders(directProperties?.Element(W + (cellBorders ? "tcBorders" : "tblBorders"))));
            return result;
        }

        public List<XElement> GetParagraphProperties(XElement paragraph)
        {
            var pPr = paragraph.Element(W + "pPr");
            var styleId = (string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val") ?? _defaultParagraphStyle;
            var properties = new List<XElement>();
            if (_defaultParagraphProperties != null) properties.Add(_defaultParagraphProperties);
            properties.AddRange(GetStyleChain(styleId, "paragraph")
                .Select(style => style.Element(W + "pPr"))
                .OfType<XElement>());
            if (pPr != null) properties.Add(pPr);
            return properties;
        }

        public string? GetValue(IEnumerable<XElement> sources, string name) =>
            sources.Select(source => (string?)source.Element(W + name)?.Attribute(W + "val"))
                .LastOrDefault(value => value != null);

        public string? GetAttribute(IEnumerable<XElement> sources, string name, string attribute) =>
            sources.Select(source => (string?)source.Element(W + name)?.Attribute(W + attribute))
                .LastOrDefault(value => value != null);

        public ResolvedRun ResolveRun(XElement paragraph, XElement? run)
        {
            var pPr = paragraph.Element(W + "pPr");
            var pStyleId = (string?)pPr?.Element(W + "pStyle")?.Attribute(W + "val") ?? _defaultParagraphStyle;
            var sources = new List<XElement>();
            if (_defaultRunProperties != null) sources.Add(_defaultRunProperties);
            sources.AddRange(GetStyleChain(pStyleId, "paragraph")
                .Select(style => style.Element(W + "rPr"))
                .OfType<XElement>());
            var paragraphRunProperties = pPr?.Element(W + "rPr");
            if (paragraphRunProperties != null) sources.Add(paragraphRunProperties);

            var runProperties = run?.Element(W + "rPr");
            var characterStyleId = (string?)runProperties?.Element(W + "rStyle")?.Attribute(W + "val");
            sources.AddRange(GetStyleChain(characterStyleId, "character")
                .Select(style => style.Element(W + "rPr"))
                .OfType<XElement>());
            if (runProperties != null) sources.Add(runProperties);

            var verticalAlignment = GetValue(sources, "vertAlign");
            return new ResolvedRun
            {
                FontName = GetFontName(sources) ?? "Arial",
                FontSize = GetFontSize(sources),
                Bold = GetBoolean(sources, "b"),
                Italic = GetBoolean(sources, "i"),
                Underline = GetUnderline(sources),
                Strike = GetBoolean(sources, "strike"),
                VerticalAlignment = verticalAlignment
            };
        }

        private IReadOnlyList<XElement> GetStyleChain(string? styleId, string type)
        {
            var chain = new List<XElement>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            while (!string.IsNullOrEmpty(styleId) && seen.Add(styleId!) &&
                _styles.TryGetValue(styleId!, out var style))
            {
                if ((string?)style.Attribute(W + "type") == type) chain.Add(style);
                styleId = (string?)style.Element(W + "basedOn")?.Attribute(W + "val");
            }
            chain.Reverse();
            return chain;
        }

        private string? GetFontName(IReadOnlyList<XElement> sources)
        {
            for (var i = sources.Count - 1; i >= 0; i--)
            {
                var fonts = sources[i].Element(W + "rFonts");
                if (fonts == null) continue;
                var name = (string?)fonts.Attribute(W + "hAnsi") ??
                    (string?)fonts.Attribute(W + "ascii") ??
                    (string?)fonts.Attribute(W + "eastAsia") ??
                    (string?)fonts.Attribute(W + "cs");
                if (!string.IsNullOrWhiteSpace(name)) return name;
                var theme = (string?)fonts.Attribute(W + "hAnsiTheme") ??
                    (string?)fonts.Attribute(W + "asciiTheme") ??
                    (string?)fonts.Attribute(W + "eastAsiaTheme") ??
                    (string?)fonts.Attribute(W + "cstheme");
                var themedName = ResolveThemeFont(theme);
                if (!string.IsNullOrWhiteSpace(themedName)) return themedName;
            }
            return null;
        }

        private string? ResolveThemeFont(string? theme)
        {
            if (theme == null || theme.Length == 0) return null;
            if (theme.StartsWith("major", StringComparison.OrdinalIgnoreCase)) return _majorLatinFont;
            if (theme.StartsWith("minor", StringComparison.OrdinalIgnoreCase)) return _minorLatinFont;
            return null;
        }

        private static float GetFontSize(IReadOnlyList<XElement> sources)
        {
            for (var i = sources.Count - 1; i >= 0; i--)
            {
                var value = (string?)sources[i].Element(W + "sz")?.Attribute(W + "val");
                if (float.TryParse(value, System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture, out var halfPoints) && halfPoints > 0)
                    return Math.Min(512, Math.Max(1, halfPoints / 2));
            }
            return 10;
        }

        private static bool GetBoolean(IReadOnlyList<XElement> sources, string name)
        {
            XElement? value = null;
            foreach (var source in sources)
                if (source.Element(W + name) is { } property) value = property;
            if (value is null) return false;
            return !IsFalse((string?)value!.Attribute(W + "val"));
        }

        private static bool GetUnderline(IReadOnlyList<XElement> sources)
        {
            XElement? value = null;
            foreach (var source in sources)
                if (source.Element(W + "u") is { } property) value = property;
            if (value is null) return false;
            var setting = (string?)value!.Attribute(W + "val");
            return !IsFalse(setting) && !string.Equals(setting, "none", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(setting, "nil", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsTrue(string? value) =>
            string.Equals(value, "1", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(value, "true", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(value, "on", StringComparison.OrdinalIgnoreCase);

        private static bool IsFalse(string? value) =>
            string.Equals(value, "0", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(value, "false", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(value, "off", StringComparison.OrdinalIgnoreCase);
    }

    private sealed class ResolvedRun
    {
        public string? FontName { get; set; }
        public float FontSize { get; set; }
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public bool Underline { get; set; }
        public bool Strike { get; set; }
        public string? VerticalAlignment { get; set; }
    }
}
