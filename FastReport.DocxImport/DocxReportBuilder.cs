using System.Drawing;
using System.Windows.Forms;
using FastReport;
using FastReport.Table;
using FastReport.Utils;

namespace FastReport.DocxImport;

internal static class DocxReportBuilder
{
    private const float MinimumBlockHeight = 18;
    private static readonly float GridStep = 2.5f * Units.Millimeters;

    public static void Build(Report report, DocxDocument document)
    {
        report.Clear();
        report.DoublePass = HasTotalPagesField(document.Blocks) ||
            HasTotalPagesField(document.HeaderBlocks) || HasTotalPagesField(document.FooterBlocks);
        var page = new ReportPage();
        report.Pages.Add(page);
        page.CreateUniqueName();

        ApplyPageLayout(page, document.PageLayout);
        var width = Math.Max(GridStep,
            SnapDown((page.PaperWidth - page.LeftMargin - page.RightMargin) * Units.Millimeters));
        var band = new DataBand
        {
            Width = width,
            Height = SnapUp(MinimumBlockHeight),
            CanGrow = true,
            CanBreak = true
        };
        page.Bands.Add(band);
        band.CreateUniqueName();
        AddBlocks(band, document.Blocks, width);

        if (document.HeaderBlocks.Count > 0)
        {
            var header = new PageHeaderBand { Width = width, Height = SnapUp(MinimumBlockHeight), CanGrow = true };
            page.PageHeader = header;
            header.CreateUniqueName();
            AddBlocks(header, document.HeaderBlocks, width);
        }

        if (document.FooterBlocks.Count > 0)
        {
            var footer = new PageFooterBand { Width = width, Height = SnapUp(MinimumBlockHeight), CanGrow = true };
            page.PageFooter = footer;
            footer.CreateUniqueName();
            AddBlocks(footer, document.FooterBlocks, width);
        }
    }

    private static void AddBlocks(BandBase band, IReadOnlyList<DocxBlock> blocks, float width)
    {
        var top = 0f;
        foreach (var block in blocks)
        {
            if (block is DocxParagraph paragraph)
                AddParagraph(band, paragraph, width, ref top);
            else if (block is DocxSpacer spacer)
                top += SnapUp(spacer.Height);
            else if (block is DocxTable table)
                AddTable(band, table, width, ref top);
            else if (block is DocxImage image)
                AddImage(band, image, width, ref top);
        }
        band.Height = SnapUp(Math.Max(MinimumBlockHeight, top));
    }

    private static bool HasTotalPagesField(IEnumerable<DocxBlock> blocks) =>
        blocks.Any(block => block switch
        {
            DocxParagraph paragraph => paragraph.Runs.Any(run =>
                run.DynamicField && run.Text == "[TotalPages]"),
            DocxTable table => table.Rows.SelectMany(row => row).Any(cell =>
                cell.Runs.Any(run => run.DynamicField && run.Text == "[TotalPages]")),
            _ => false
        });

    private static void ApplyPageLayout(ReportPage page, DocxPageLayout layout)
    {
        if (layout.Landscape is bool landscape) page.Landscape = landscape;
        if (layout.WidthMillimeters is float width) page.PaperWidth = width;
        if (layout.HeightMillimeters is float height) page.PaperHeight = height;
        if (layout.LeftMarginMillimeters is float left) page.LeftMargin = left;
        if (layout.RightMarginMillimeters is float right) page.RightMargin = right;
        if (layout.TopMarginMillimeters is float top) page.TopMargin = top;
        if (layout.BottomMarginMillimeters is float bottom) page.BottomMargin = bottom;
    }

    private static float MeasureCellHeight(DocxTableCell cell, float width, Padding padding)
    {
        var text = GetText(cell.Runs, cell.TextRenderType, cell.FontName, cell.FontSize);
        if (cell.TextRenderType == TextRenderType.HtmlParagraph)
        {
            text = System.Text.RegularExpressions.Regex.Replace(text, "<[^>]*>", "");
            text = System.Net.WebUtility.HtmlDecode(text);
        }
        text = text.Replace("\t", "    ");
        if (string.IsNullOrWhiteSpace(text)) return 0;

        var fontSize = Math.Max(cell.FontSize,
            cell.Runs.Select(run => run.FontSize).DefaultIfEmpty(cell.FontSize).Max());
        using var font = CreateFont(cell.FontName, fontSize, cell.FontStyle);
        var contentWidth = Math.Max(1, (int)Math.Floor(width - padding.Horizontal - 2));
        var measured = TextRenderer.MeasureText(text, font,
            new Size(contentWidth, 100000),
            TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl | TextFormatFlags.NoPadding);
        return measured.Height + padding.Vertical + 2;
    }

    private static void AddParagraph(BandBase band, DocxParagraph paragraph, float width, ref float top)
    {
        var left = SnapUp(Clamp(paragraph.Indent, 0, Math.Max(0, width - GridStep)));
        var text = CreateTextObject(GetText(paragraph.Runs, paragraph.TextRenderType,
                paragraph.FontName, paragraph.FontSize),
            left, SnapUp(top + paragraph.SpacingBefore),
            Math.Max(GridStep, SnapDown(width - left)), MinimumBlockHeight, paragraph.Alignment,
            CreateObjectBorder(paragraph.Borders),
            paragraph.FontName, paragraph.FontSize, paragraph.FontStyle, paragraph.TextRenderType,
            paragraph.AllowExpressions);
        band.Objects.Add(text);
        text.CreateUniqueName();
        text.Height = SnapUp(Math.Max(MinimumBlockHeight, text.CalcHeight()));
        top = text.Top + text.Height + paragraph.SpacingAfter;
        band.Height = Math.Max(band.Height, SnapUp(top));
    }

    private static void AddTable(BandBase band, DocxTable source, float width, ref float top)
    {
        if (source.Rows.Count == 0) return;

        var indent = SnapUp(Clamp(source.Indent, 0, Math.Max(0, width - GridStep)));
        var columnWidths = FitColumns(source.ColumnWidths, Math.Max(GridStep, SnapDown(width - indent)));
        var rowHeights = source.RowHeights
            .Select(height => SnapUp(Math.Max(MinimumBlockHeight, height)))
            .ToArray();
        var columnCount = columnWidths.Length;
        var table = new TableObject
        {
            Left = indent,
            Top = SnapUp(top),
            CanBreak = true
        };
        table.ColumnCount = columnCount;
        table.RowCount = source.Rows.Count;

        for (var column = 0; column < columnCount; column++)
            table.Columns[column].Width = columnWidths[column];

        var segments = new Dictionary<(int Row, int Column), DocxTableCell>();
        for (var row = 0; row < source.Rows.Count; row++)
        {
            table.Rows[row].Height = rowHeights[row];
            table.Rows[row].AutoSize = false;
            table.Rows[row].CanBreak = true;
            foreach (var segment in source.Rows[row])
            {
                for (var column = segment.GridStart;
                     column < segment.GridStart + segment.ColumnSpan && column < columnCount;
                     column++)
                    segments[(row, column)] = segment;
            }
        }

        for (var row = 0; row < source.Rows.Count; row++)
        {
            for (var column = 0; column < columnCount; column++)
            {
                var cell = table[column, row];
                segments.TryGetValue((row, column), out var segment);
                var anchor = segment == null || segment.IsContinuation || segment.GridStart != column
                    ? null
                    : segment;
                cell.Text = anchor == null ? "" : GetText(anchor.Runs, anchor.TextRenderType,
                    anchor.FontName, anchor.FontSize);
                cell.AllowExpressions = anchor?.AllowExpressions ?? false;
                cell.TextRenderType = anchor?.TextRenderType ?? TextRenderType.Default;
                cell.HorzAlign = anchor?.Alignment ?? HorzAlign.Left;
                cell.VertAlign = VertAlign.Top;
                if (anchor != null) cell.Font = CreateFont(anchor.FontName, anchor.FontSize, anchor.FontStyle);
                cell.WordWrap = true;
                cell.CanGrow = true;
                cell.Padding = new Padding(3, 2, 3, 2);
                cell.Border = CreateBorder(source, segment, row, column, columnCount);

                if (anchor == null) continue;

                anchor.ColumnSpan = Clamp(anchor.ColumnSpan, 1, columnCount - anchor.GridStart);
                anchor.RowSpan = Clamp(anchor.RowSpan, 1, source.Rows.Count - row);
                cell.ColSpan = anchor.ColumnSpan;
                cell.RowSpan = anchor.RowSpan;

                var cellWidth = columnWidths.Skip(column).Take(anchor.ColumnSpan).Sum();
                var currentHeight = rowHeights.Skip(row).Take(anchor.RowSpan).Sum();
                var measured = MeasureCellHeight(anchor, cellWidth, cell.Padding);
                if (measured > currentHeight)
                    rowHeights[row + anchor.RowSpan - 1] += SnapUp(measured - currentHeight);
            }
        }

        for (var row = 0; row < rowHeights.Length; row++)
            table.Rows[row].Height = rowHeights[row];
        table.Width = columnWidths.Sum();
        table.Height = rowHeights.Sum();

        band.Objects.Add(table);
        table.CreateUniqueName();
        for (var column = 0; column < table.ColumnCount; column++)
            table.Columns[column].CreateUniqueName();
        for (var row = 0; row < table.RowCount; row++)
        {
            table.Rows[row].CreateUniqueName();
            for (var column = 0; column < table.ColumnCount; column++)
                table[column, row].CreateUniqueName();
        }
        var height = rowHeights.Sum();
        top = table.Top + height;
        band.Height = Math.Max(band.Height, SnapUp(top));
    }

    private static void AddImage(BandBase band, DocxImage source, float availableWidth, ref float top)
    {
        if (source.Data.Length == 0) return;
        var sourceWidth = !float.IsNaN(source.Width) && !float.IsInfinity(source.Width) && source.Width > 0
            ? source.Width : GridStep;
        var sourceHeight = !float.IsNaN(source.Height) && !float.IsInfinity(source.Height) && source.Height > 0
            ? source.Height : GridStep;
        var maxWidth = Math.Max(GridStep, SnapDown(availableWidth - SnapUp(Math.Max(0, source.Indent))));
        var scale = Math.Min(1, maxWidth / sourceWidth);
        var width = Math.Max(GridStep, SnapUp(sourceWidth * scale));
        var height = Math.Max(GridStep, SnapUp(sourceHeight * scale));
        if (width > maxWidth) width = SnapDown(maxWidth);
        var left = SnapUp(Math.Max(0, source.Indent));
        if (source.Alignment == HorzAlign.Center)
            left = SnapUp(left + Math.Max(0, (maxWidth - width) / 2));
        else if (source.Alignment == HorzAlign.Right)
            left = SnapUp(left + Math.Max(0, maxWidth - width));
        var image = new PictureObject
        {
            Left = left,
            Top = SnapUp(top),
            Width = width,
            Height = height,
            SizeMode = PictureBoxSizeMode.Zoom,
            CanGrow = true
        };
        image.SetImageData(source.Data);
        band.Objects.Add(image);
        image.CreateUniqueName();
        top = image.Top + image.Height;
    }

    private static float[] FitColumns(float[] source, float width)
    {
        var columns = source.Length == 0 ? new[] { width } : source
            .Select(value => float.IsNaN(value) || float.IsInfinity(value) ? 0 : Math.Max(0, value))
            .ToArray();
        var total = columns.Sum();
        var availableUnits = (int)Math.Floor(width / GridStep + 0.00001d);
        var targetUnits = total <= 0
            ? availableUnits
            : Math.Min(availableUnits, Math.Max(columns.Length, (int)Math.Ceiling(total / GridStep - 0.00001d)));
        if (targetUnits < columns.Length)
            throw new InvalidDataException("DOCX table has more columns than fit on the FastReport 0.25 cm grid.");

        var weights = total > 0 ? columns : Enumerable.Repeat(1f, columns.Length).ToArray();
        var weightTotal = weights.Sum();
        var quotas = weights.Select(weight => weight / weightTotal * targetUnits).ToArray();
        var units = quotas.Select(quota => Math.Max(1, (int)Math.Floor(quota))).ToArray();
        while (units.Sum() > targetUnits)
        {
            var index = Enumerable.Range(0, units.Length)
                .Where(i => units[i] > 1)
                .OrderByDescending(i => units[i] - quotas[i])
                .First();
            units[index]--;
        }
        while (units.Sum() < targetUnits)
        {
            var index = Enumerable.Range(0, units.Length)
                .OrderByDescending(i => quotas[i] - units[i])
                .First();
            units[index]++;
        }
        return units.Select(unit => unit * GridStep).ToArray();
    }

    private static int Clamp(int value, int min, int max) => Math.Min(Math.Max(value, min), max);

    private static float Clamp(float value, float min, float max) => Math.Min(Math.Max(value, min), max);

    private static float SnapUp(float value) =>
        value <= 0 ? 0 : (float)(Math.Ceiling(value / GridStep - 0.00001d) * GridStep);

    private static float SnapDown(float value) =>
        value <= 0 ? 0 : (float)(Math.Floor(value / GridStep + 0.00001d) * GridStep);

    private static TextObject CreateTextObject(
        string value, float left, float top, float width, float height, HorzAlign alignment,
        Border? border = null, string? fontName = null, float fontSize = 10,
        FontStyle fontStyle = FontStyle.Regular, TextRenderType textRenderType = TextRenderType.Default,
        bool allowExpressions = false)
    {
        return new TextObject
        {
            Left = left,
            Top = top,
            Width = width,
            Height = Math.Max(1, height),
            CanGrow = true,
            CanBreak = true,
            AllowExpressions = allowExpressions,
            TextRenderType = textRenderType,
            HorzAlign = alignment,
            VertAlign = VertAlign.Top,
            Font = CreateFont(fontName, fontSize, fontStyle),
            Padding = new Padding(3, 2, 3, 2),
            Border = border ?? new Border { Lines = BorderLines.None },
            Text = value
        };
    }

    private static Font CreateFont(string? fontName, float fontSize, FontStyle fontStyle = FontStyle.Regular)
    {
        var family = string.IsNullOrWhiteSpace(fontName) ? "Arial" : fontName;
        return new Font(family, Math.Max(1, Math.Min(512, fontSize)), fontStyle);
    }

    private static string GetText(
        IReadOnlyList<DocxInlineRun> runs, TextRenderType renderType, string? baseFontName, float baseFontSize)
    {
        if (renderType == TextRenderType.Default)
            return string.Concat(runs.Select(run => run.Text));

        var result = new System.Text.StringBuilder();
        foreach (var run in runs)
        {
            var text = EscapeHtml(run.Text);
            var styles = new List<string>();
            if (run.Bold) styles.Add("font-weight:bold");
            if (run.Italic) styles.Add("font-style:italic");
            if (run.Underline || run.Strike)
            {
                var decoration = new List<string>();
                if (run.Underline) decoration.Add("underline");
                if (run.Strike) decoration.Add("line-through");
                styles.Add("text-decoration:" + string.Join(" ", decoration));
            }
            if (run.VerticalAlignment == "superscript") styles.Add("vertical-align:super");
            else if (run.VerticalAlignment == "subscript") styles.Add("vertical-align:sub");
            if (!string.Equals(run.FontName, baseFontName, StringComparison.Ordinal) &&
                !string.IsNullOrWhiteSpace(run.FontName))
                styles.Add("font-family:'" + EscapeCssString(run.FontName!) + "'");
            if (Math.Abs(run.FontSize - baseFontSize) > 0.01f)
                styles.Add("font-size:" + run.FontSize.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture) + "pt");

            if (styles.Count == 0) result.Append(text);
            else result.Append("<span style=\"").Append(EscapeHtmlAttribute(string.Join(";", styles)))
                .Append("\">").Append(text).Append("</span>");
        }
        return result.ToString();
    }

    private static string EscapeHtml(string value) =>
        value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

    private static string EscapeHtmlAttribute(string value) =>
        EscapeHtml(value).Replace("\"", "&quot;");

    private static string EscapeCssString(string value) =>
        value.Replace("\\", "\\\\").Replace("'", "\\'");

    private static Border CreateObjectBorder(DocxTableBorders? source)
    {
        var result = new Border { Lines = BorderLines.None, Color = Color.Black, Width = 0.5f };
        var lines = BorderLines.None;
        AddLine(source?.Top, result.TopLine, BorderLines.Top);
        AddLine(source?.Bottom, result.BottomLine, BorderLines.Bottom);
        AddLine(source?.Left, result.LeftLine, BorderLines.Left);
        AddLine(source?.Right, result.RightLine, BorderLines.Right);
        result.Lines = lines;
        return result;

        void AddLine(DocxBorderSide? side, BorderLine line, BorderLines flag)
        {
            if (side == null || !side.Enabled) return;
            line.Color = side.Color;
            line.Width = side.Width;
            line.Style = LineStyle.Solid;
            lines |= flag;
        }
    }

    private static Border CreateBorder(
        DocxTable table, DocxTableCell? cell, int row, int column, int columnCount)
    {
        var start = cell?.GridStart ?? column;
        var end = start + (cell?.ColumnSpan ?? 1) - 1;
        var bottomRow = Math.Min(table.Rows.Count, row + (cell?.RowSpan ?? 1)) - 1;
        var top = ResolveBorder(cell?.Borders.Top, row == 0 ? table.Borders.Top : table.Borders.InsideH);
        var bottom = ResolveBorder(cell?.Borders.Bottom,
            bottomRow == table.Rows.Count - 1 ? table.Borders.Bottom : table.Borders.InsideH);
        var left = ResolveBorder(cell?.Borders.Left, start == 0 ? table.Borders.Left : table.Borders.InsideV);
        var right = ResolveBorder(cell?.Borders.Right, end == columnCount - 1 ? table.Borders.Right : table.Borders.InsideV);

        var result = new Border();
        result.Color = Color.Black;
        result.Width = 0.5f;
        var lines = BorderLines.None;
        AddLine(top, result.TopLine, BorderLines.Top);
        AddLine(bottom, result.BottomLine, BorderLines.Bottom);
        AddLine(left, result.LeftLine, BorderLines.Left);
        AddLine(right, result.RightLine, BorderLines.Right);
        result.Lines = lines;
        return result;

        void AddLine(DocxBorderSide? side, BorderLine line, BorderLines flag)
        {
            if (side == null)
                side = new DocxBorderSide { Enabled = true, Width = 0.5f, Color = Color.Black };
            if (!side.Enabled) return;
            line.Color = side.Color;
            line.Width = side.Width;
            line.Style = LineStyle.Solid;
            lines |= flag;
        }
    }

    private static DocxBorderSide? ResolveBorder(DocxBorderSide? cellSide, DocxBorderSide? tableSide) =>
        cellSide ?? tableSide;
}
