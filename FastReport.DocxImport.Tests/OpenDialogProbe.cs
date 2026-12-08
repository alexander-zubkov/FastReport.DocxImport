using System.Runtime.InteropServices;
using System.Text;
using FastReport.Design;

internal static class OpenDialogProbe
{
    private delegate bool WindowVisitor(IntPtr window, IntPtr data);

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();

    [DllImport("user32.dll")]
    private static extern bool EnumThreadWindows(uint threadId, WindowVisitor visitor, IntPtr data);

    [DllImport("user32.dll")]
    private static extern bool EnumChildWindows(IntPtr parent, WindowVisitor visitor, IntPtr data);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr window, StringBuilder name, int maximum);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr SendMessage(IntPtr window, uint message, IntPtr wParam, StringBuilder? lParam);

    [DllImport("user32.dll")]
    private static extern bool PostMessage(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);

    public static void Check(Designer designer)
    {
        var threadId = GetCurrentThreadId();
        var result = new List<string>();
        Exception? error = null;
        var worker = new Thread(() =>
        {
            try
            {
                for (var attempt = 0; attempt < 200; attempt++)
                {
                    var found = false;
                    EnumThreadWindows(threadId, (window, _) =>
                    {
                        var className = new StringBuilder(256);
                        GetClassName(window, className, className.Capacity);
                        if (className.ToString() != "#32770") return true;
                        found = true;
                        EnumChildWindows(window, (child, _) =>
                        {
                            var childClass = new StringBuilder(256);
                            GetClassName(child, childClass, childClass.Capacity);
                            if (childClass.ToString() != "ComboBox") return true;
                            int count = SendMessage(child, 0x0146, IntPtr.Zero, null).ToInt32();
                            if (count < 0 || count > 1000) return true;
                            for (int i = 0; i < count; i++)
                            {
                                int length = SendMessage(child, 0x0149, (IntPtr)i, null).ToInt32();
                                if (length < 0 || length > 10000) continue;
                                var text = new StringBuilder(length + 1);
                                SendMessage(child, 0x0148, (IntPtr)i, text);
                                result.Add(text.ToString());
                            }
                            return true;
                        }, IntPtr.Zero);
                        PostMessage(window, 0x0010, IntPtr.Zero, IntPtr.Zero);
                        return false;
                    }, IntPtr.Zero);
                    if (found) return;
                    Thread.Sleep(50);
                }
                throw new TimeoutException("Open dialog was not found.");
            }
            catch (Exception ex) { error = ex; }
        }) { IsBackground = true };
        worker.Start();
        designer.cmdOpen.Invoke();
        if (!worker.Join(12000)) throw new TimeoutException("Open dialog probe did not finish.");
        if (error != null) throw new InvalidOperationException("Open dialog probe failed.", error);
        Console.WriteLine("Open dialog choices: " + string.Join(" | ", result));
        var expectedName = FastReport.Utils.Res.Get("FileFilters,DocxFile").Split('|')[0];
        if (!result.Any(s => s.IndexOf(expectedName, StringComparison.Ordinal) >= 0))
            throw new InvalidOperationException("DOCX filter was not found in the Open dialog.");
    }
}
