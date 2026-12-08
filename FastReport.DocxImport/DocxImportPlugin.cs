using FastReport;
using FastReport.Design;
using FastReport.Utils;

namespace FastReport.DocxImport;

public sealed class DocxImportPlugin : ImportPlugin
{
    public DocxImportPlugin(Designer designer) : base(designer)
    {
        Filter = GetFilter();
    }

    protected override string GetFilter() => Res.Get("FileFilters,DocxFile");

    public override void LoadReport(Report report, string filename)
    {
        if (filename == null) throw new ArgumentNullException(nameof(filename));
        using var stream = File.OpenRead(filename);
        LoadReport(report, stream);
    }

    public override void LoadReport(Report report, Stream file)
    {
        if (report == null) throw new ArgumentNullException(nameof(report));
        if (file == null) throw new ArgumentNullException(nameof(file));
        var document = DocxTextReader.Read(file);
        DocxReportBuilder.Build(report, document);
    }
}
