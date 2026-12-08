using FastReport.Design;
using FastReport.Utils;

namespace FastReport.DocxImport;

public sealed class DocxAssemblyInitializer : AssemblyInitializerBase
{
    private static readonly object Sync = new();
    private static bool registered;

    public DocxAssemblyInitializer()
    {
        Register();
    }

    public static void Register()
    {
        lock (Sync)
        {
            if (registered) return;
            DesignerPlugins.Add(typeof(DocxImportPlugin));
            registered = true;
        }
    }
}
