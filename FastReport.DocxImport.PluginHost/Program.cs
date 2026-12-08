using System.Windows.Forms;
using System.Runtime.CompilerServices;
using FastReport;
using FastReport.Design;
using Config = FastReport.Utils.Config;

internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.ThrowException);
        if (args.Length != 1) throw new ArgumentException("Expected an isolated config directory.");
        Config.Folder = args[0];
        Run();
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static void Run()
    {
        using var report = new Report();
        Console.WriteLine("Config folder: " + Config.Folder);
        Console.WriteLine("Configured plugins: " + Config.Root.FindItem("Plugins").Count);
        Console.WriteLine("Loaded plugin assemblies: " + string.Join(", ", AppDomain.CurrentDomain.GetAssemblies()
            .Where(a => a.GetName().Name == "FastReport.DocxImport").Select(a => a.Location)));
        using var designer = new Designer { Report = report };
        var plugin = designer.Plugins.OfType<ImportPlugin>()
            .SingleOrDefault(p => p.GetType().FullName == "FastReport.DocxImport.DocxImportPlugin");
        if (plugin == null || !plugin.Filter.Contains("*.docx"))
            throw new InvalidOperationException("Configured DOCX plugin was not registered.");
        Console.WriteLine("Configured plugin discovered: " + plugin.Filter);
        OpenDialogProbe.Check(designer);
    }
}
