using BitrixLeadImporter;

internal static class Program
{
    private static async Task<int> Main()
    {
        try
        {
            AppStorage.EnsureInitialized();
            var settings = AppStorage.LoadSettings();
            if (string.IsNullOrWhiteSpace(settings.BitrixWebhook))
            {
                throw new InvalidOperationException("BITRIX_WEBHOOK is not configured.");
            }

            var client = new BitrixClient(settings.BitrixWebhook);
            var metadata = new BitrixMetadataService(client, settings);
            Console.WriteLine($"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Loading CRM metadata...");
            var config = await metadata.ResolveAsync(CancellationToken.None);

            Console.WriteLine($"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Loading users...");
            var users = await metadata.LoadUsersAsync(CancellationToken.None);

            Console.WriteLine($"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Building analytics report...");
            var service = new AnalyticsReportService(client, settings, config, users);
            var report = await service.BuildReportAsync(
                new Progress<string>(message => Console.WriteLine($"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}")),
                CancellationToken.None);

            Console.WriteLine($"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Analytics report created: {report}");
            return 0;
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Scheduled analytics error: {ex}");
            Console.Error.WriteLine(ex);
            return 1;
        }
    }
}
