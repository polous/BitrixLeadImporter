namespace BitrixLeadImporter;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        AppStorage.EnsureInitialized();
        ApplicationConfiguration.Initialize();
        Application.Run(new MainForm());
    }
}
