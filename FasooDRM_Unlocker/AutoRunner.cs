using System.IO;
using System.Text;
using FasooDRM.Core;

namespace FasooDRM_Unlocker;

/// <summary>
/// Command-line mode used for testing/deployment:
///   FasooDRM_Unlocker.exe --auto [--output "D:\some\folder"]
/// It unlocks every document that is open right now and writes a log to
/// %TEMP%\fasoodrm_unlocker.log.
/// </summary>
internal static class AutoRunner
{
    public static int Run(string[] args)
    {
        string? outputDir = null;
        for (int i = 0; i < args.Length - 1; i++)
        {
            if (args[i].Equals("--output", StringComparison.OrdinalIgnoreCase)
                || args[i].Equals("/output", StringComparison.OrdinalIgnoreCase))
            {
                outputDir = args[i + 1];
            }
        }

        var log = new StringBuilder();
        log.AppendLine("Fasoo DRM Unlocker " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
        if (outputDir is not null) log.AppendLine("Output: " + outputDir);

        List<UnlockResult> results;
        try
        {
            results = OfficeUnlocker.UnlockAll(outputDir);
        }
        catch (Exception ex)
        {
            log.AppendLine("FATAL: " + ex);
            Write(log.ToString());
            return 2;
        }

        foreach (UnlockResult r in results)
        {
            log.AppendLine($"[{(r.Success ? "OK" : "FAIL")}] {r.AppName} | {r.Source} | {r.Output} | {r.Message}");
        }

        if (results.Count == 0) log.AppendLine("Không tìm thấy tài liệu nào đang mở.");
        log.AppendLine($"Tổng: {results.Count}, thành công: {results.Count(r => r.Success)}, lỗi: {results.Count(r => !r.Success)}");

        Write(log.ToString());
        return results.Any(r => !r.Success) ? 1 : 0;
    }

    private static void Write(string text)
    {
        try
        {
            string path = Path.Combine(Path.GetTempPath(), "fasoodrm_unlocker.log");
            File.WriteAllText(path, text, new UTF8Encoding(false));
        }
        catch
        {
            // A log failure must not take the app down.
        }
    }
}
