namespace XlClean.App;

using XlClean.Update;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        // An upgrade runs the downloaded executable with --version before it
        // replaces this one, so this must answer without opening a window.
        if (args is ["--version"])
        {
            Console.Out.Write($"xlclean {DesktopUpdates.Version}\n");
            Console.Out.Flush();
            return 0;
        }

        SelfUpdater.RemoveLeftovers(Environment.ProcessPath ?? string.Empty);
        ApplicationConfiguration.Initialize();
        Application.Run(new MainForm());
        return 0;
    }
}
