using FastReport;
using FastReport.Design;

namespace FastReport.DocxImport;

public static class DocxDesignerImporter
{
    public static void Open(Designer designer, string filename)
    {
        if (designer == null) throw new ArgumentNullException(nameof(designer));
        if (filename == null) throw new ArgumentNullException(nameof(filename));
        var report = new Report();
        var attached = false;
        try
        {
            new DocxImportPlugin(designer).LoadReport(report, filename);
            designer.Report = report;
            attached = true;
            designer.SetModified();
        }
        finally
        {
            if (!attached) report.Dispose();
        }
    }
}
