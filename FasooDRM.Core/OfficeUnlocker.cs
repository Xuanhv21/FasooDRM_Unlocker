using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace FasooDRM.Core;

public enum OfficeApp
{
    Excel,
    Word,
    PowerPoint,
}

public sealed class DocEntry
{
    public DocEntry(OfficeApp app, string fullName)
    {
        App = app;
        FullName = fullName;
    }

    public OfficeApp App { get; }
    public string FullName { get; }
    public string AppName => App switch
    {
        OfficeApp.Excel => "Excel",
        OfficeApp.Word => "Word",
        _ => "PowerPoint",
    };
    public string FileName => Path.GetFileName(FullName);
}

public sealed class UnlockResult
{
    public OfficeApp App { get; init; }
    public string Source { get; init; } = "";
    public string Output { get; set; } = "";
    public bool Success { get; set; }
    public string Message { get; set; } = "";

    public string AppName => App switch
    {
        OfficeApp.Excel => "Excel",
        OfficeApp.Word => "Word",
        _ => "PowerPoint",
    };
}

/// <summary>
/// Reads the documents that are already open in Word, Excel and PowerPoint,
/// and writes unlocked copies next to them. It never opens a file itself
/// (Fasoo blocks Office's Open call), it only attaches to running instances.
/// </summary>
public static class OfficeUnlocker
{
    private const string ExcelProgId = "Excel.Application";
    private const string WordProgId = "Word.Application";
    private const string PptProgId = "PowerPoint.Application";

    [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
    private static extern int CLSIDFromProgID(string progId, out Guid clsid);

    [DllImport("oleaut32.dll", PreserveSig = false)]
    private static extern void GetActiveObject(
        ref Guid rclsid,
        IntPtr reserved,
        [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

    public static List<DocEntry> Scan(out List<string> notes)
    {
        var localNotes = new List<string>();
        var docs = new List<DocEntry>();

        WithApp(ExcelProgId, app =>
        {
            try { ScanExcel(app, docs); }
            catch (Exception ex) { localNotes.Add("Excel: " + Describe(ex)); }
        });

        WithApp(WordProgId, app =>
        {
            try { ScanWord(app, docs); }
            catch (Exception ex) { localNotes.Add("Word: " + Describe(ex)); }
        });

        WithApp(PptProgId, app =>
        {
            try { ScanPowerPoint(app, docs); }
            catch (Exception ex) { localNotes.Add("PowerPoint: " + Describe(ex)); }
        });

        notes = localNotes;
        return docs;
    }

    public static List<UnlockResult> UnlockAll(string? outputDir = null, Action<UnlockResult>? progress = null)
    {
        var results = new List<UnlockResult>();

        WithApp(ExcelProgId, app =>
        {
            try { UnlockExcel(app, outputDir, results, progress, null); }
            catch (Exception ex) { Report(results, progress, new UnlockResult { App = OfficeApp.Excel, Message = "Lỗi ứng dụng: " + Describe(ex) }); }
        });

        WithApp(WordProgId, app =>
        {
            try { UnlockWord(app, outputDir, results, progress, null); }
            catch (Exception ex) { Report(results, progress, new UnlockResult { App = OfficeApp.Word, Message = "Lỗi ứng dụng: " + Describe(ex) }); }
        });

        WithApp(PptProgId, app =>
        {
            try { UnlockPowerPoint(app, outputDir, results, progress, null); }
            catch (Exception ex) { Report(results, progress, new UnlockResult { App = OfficeApp.PowerPoint, Message = "Lỗi ứng dụng: " + Describe(ex) }); }
        });

        return results;
    }

    /// <summary>
    /// Returns the Office application that owns a file extension, or null if
    /// the extension is not a supported Office document.
    /// </summary>
    public static OfficeApp? AppForPath(string path)
    {
        string ext = Path.GetExtension(path).ToLowerInvariant();
        return ext switch
        {
            ".doc" or ".docx" or ".docm" or ".dot" or ".dotx" or ".dotm" or ".rtf" => OfficeApp.Word,
            ".xls" or ".xlsx" or ".xlsm" or ".xlsb" or ".xlt" or ".xltx" or ".xltm" => OfficeApp.Excel,
            ".ppt" or ".pptx" or ".pptm" or ".pps" or ".ppsx" or ".ppsm" or ".pot" or ".potx" or ".potm" => OfficeApp.PowerPoint,
            _ => null,
        };
    }

    /// <summary>
    /// Unlocks only the given files. The files must already be open in their
    /// Office application (the UI opens them before calling this method).
    /// </summary>
    public static List<UnlockResult> UnlockFiles(
        IEnumerable<string> files,
        string? outputDir = null,
        Action<UnlockResult>? progress = null)
    {
        var results = new List<UnlockResult>();
        var requested = new List<(string Path, OfficeApp App)>();
        var seenRequested = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (string raw in files)
        {
            if (string.IsNullOrWhiteSpace(raw)) continue;

            string full;
            try { full = Path.GetFullPath(raw); }
            catch { continue; }
            if (!seenRequested.Add(full)) continue;

            OfficeApp? app = AppForPath(full);
            if (app is null)
            {
                Report(results, progress, new UnlockResult
                {
                    Source = full,
                    Message = "Định dạng tệp không được hỗ trợ.",
                });
                continue;
            }

            if (!File.Exists(full))
            {
                Report(results, progress, new UnlockResult
                {
                    App = app.Value,
                    Source = full,
                    Message = "Tệp không tồn tại.",
                });
                continue;
            }

            requested.Add((full, app.Value));
        }

        foreach (var group in requested.GroupBy(x => x.App))
        {
            var only = new HashSet<string>(group.Select(x => x.Path), StringComparer.OrdinalIgnoreCase);
            string progId = group.Key switch
            {
                OfficeApp.Excel => ExcelProgId,
                OfficeApp.Word => WordProgId,
                _ => PptProgId,
            };

            object? app = GetActive(progId);
            if (app is null)
            {
                foreach (string file in group.Select(x => x.Path))
                {
                    Report(results, progress, new UnlockResult
                    {
                        App = group.Key,
                        Source = file,
                        Message = $"Ứng dụng {AppName(group.Key)} chưa mở hoặc không phản hồi.",
                    });
                }
                continue;
            }

            try
            {
                switch (group.Key)
                {
                    case OfficeApp.Excel:
                        UnlockExcel(app, outputDir, results, progress, only);
                        break;
                    case OfficeApp.Word:
                        UnlockWord(app, outputDir, results, progress, only);
                        break;
                    default:
                        UnlockPowerPoint(app, outputDir, results, progress, only);
                        break;
                }
            }
            catch (Exception ex)
            {
                Report(results, progress, new UnlockResult
                {
                    App = group.Key,
                    Message = $"Lỗi ứng dụng {AppName(group.Key)}: " + Describe(ex),
                });
            }
            finally
            {
                Release(app);
            }
        }

        var seen = new HashSet<string>(
            results.Where(r => !string.IsNullOrEmpty(r.Source)).Select(r => r.Source),
            StringComparer.OrdinalIgnoreCase);

        foreach ((string file, OfficeApp app) in requested)
        {
            if (seen.Contains(file)) continue;
            Report(results, progress, new UnlockResult
            {
                App = app,
                Source = file,
                Message = $"Không tìm thấy tài liệu đang mở trong {AppName(app)}.",
            });
        }

        return results;
    }

    /// <summary>
    /// High-level entry point for GUI/CLI clients:
    /// opens the given files in Office through the shell when they are not
    /// already open (Fasoo blocks COM Open), waits until they register in the
    /// ROT, then unlocks only those files.
    /// <paramref name="status"/> receives human-readable progress messages.
    /// </summary>
    public static List<UnlockResult> UnlockPaths(
        IEnumerable<string> paths,
        string? outputDir = null,
        Action<UnlockResult>? progress = null,
        Action<string>? status = null,
        TimeSpan? openTimeout = null)
    {
        var results = new List<UnlockResult>();
        var requested = new List<(string Path, OfficeApp App)>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (string raw in paths)
        {
            if (string.IsNullOrWhiteSpace(raw)) continue;

            string full;
            try { full = Path.GetFullPath(raw); }
            catch { continue; }
            if (!seen.Add(full)) continue;

            OfficeApp? app = AppForPath(full);
            if (app is null)
            {
                Report(results, progress, new UnlockResult
                {
                    Source = full,
                    Message = "Định dạng tệp không được hỗ trợ.",
                });
                continue;
            }

            if (!File.Exists(full))
            {
                Report(results, progress, new UnlockResult
                {
                    App = app.Value,
                    Source = full,
                    Message = "Tệp không tồn tại.",
                });
                continue;
            }

            requested.Add((full, app.Value));
        }

        if (requested.Count == 0) return results;

        List<DocEntry> openDocs;
        try { openDocs = Scan(out _); }
        catch { openDocs = new List<DocEntry>(); }

        var openPaths = new HashSet<string>(
            openDocs.Select(d => d.FullName), StringComparer.OrdinalIgnoreCase);

        var failedLaunch = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var toOpen = requested
            .Where(x => !openPaths.Contains(x.Path))
            .ToList();

        foreach ((string path, OfficeApp app) in toOpen)
        {
            try
            {
                Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
                status?.Invoke("Đang mở: " + Path.GetFileName(path));
            }
            catch (Exception ex)
            {
                failedLaunch.Add(path);
                Report(results, progress, new UnlockResult
                {
                    App = app,
                    Source = path,
                    Message = "Không mở được file: " + Describe(ex),
                });
            }
        }

        var waiting = new HashSet<string>(
            toOpen.Select(x => x.Path).Where(p => !failedLaunch.Contains(p)),
            StringComparer.OrdinalIgnoreCase);

        var found = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (waiting.Count > 0)
        {
            TimeSpan timeout = openTimeout.GetValueOrDefault(TimeSpan.FromSeconds(60));
            if (timeout <= TimeSpan.Zero) timeout = TimeSpan.FromSeconds(60);

            DateTime deadline = DateTime.UtcNow.Add(timeout);
            int lastCount = -1;

            while (DateTime.UtcNow < deadline)
            {
                try
                {
                    List<DocEntry> docs = Scan(out _);
                    found.Clear();
                    foreach (DocEntry doc in docs)
                    {
                        if (waiting.Contains(doc.FullName)) found.Add(doc.FullName);
                    }
                }
                catch
                {
                    // Office can be busy while starting; try again.
                }

                if (found.Count != lastCount)
                {
                    lastCount = found.Count;
                    status?.Invoke($"Đang mở tài liệu... ({found.Count}/{waiting.Count})");
                }

                if (found.Count == waiting.Count) break;
                Thread.Sleep(800);
            }
        }

        var appByPath = requested.ToDictionary(
            x => x.Path, x => x.App, StringComparer.OrdinalIgnoreCase);

        foreach (string path in waiting)
        {
            if (found.Contains(path)) continue;
            OfficeApp app = appByPath[path];
            Report(results, progress, new UnlockResult
            {
                App = app,
                Source = path,
                Message = $"Không thấy tài liệu mở trong {AppName(app)} (Office có thể đang hiện hộp thoại).",
            });
        }

        var ready = requested
            .Where(x => openPaths.Contains(x.Path) || found.Contains(x.Path))
            .Select(x => x.Path)
            .ToList();

        if (ready.Count > 0)
            results.AddRange(UnlockFiles(ready, outputDir, progress));

        return results;
    }

    private static string AppName(OfficeApp app) => app switch
    {
        OfficeApp.Excel => "Excel",
        OfficeApp.Word => "Word",
        _ => "PowerPoint",
    };

    private static void WithApp(string progId, Action<object> action)
    {
        object? app = GetActive(progId);
        if (app is null) return;
        try { action(app); }
        finally { Release(app); }
    }

    private static object? GetActive(string progId)
    {
        try
        {
            if (CLSIDFromProgID(progId, out Guid clsid) != 0) return null;
            GetActiveObject(ref clsid, IntPtr.Zero, out object obj);
            return obj;
        }
        catch
        {
            return null;
        }
    }

    private static void Release(object? obj)
    {
        if (obj is null || !Marshal.IsComObject(obj)) return;
        try { Marshal.FinalReleaseComObject(obj); } catch { /* Office may already be gone. */ }
    }

    // ---------------------------------------------------------------- scan

    private static void ScanExcel(object app, List<DocEntry> docs)
    {
        dynamic xl = app;
        int count = Convert.ToInt32(xl.Workbooks.Count);
        for (int i = 1; i <= count; i++)
        {
            object? item = null;
            try
            {
                item = xl.Workbooks.Item(i);
                dynamic wb = item;
                if (IsExcelAddin(wb)) continue;
                AddDoc(docs, OfficeApp.Excel, TryFullName(wb));
            }
            catch { /* A workbook that is closing should not stop the scan. */ }
            finally { Release(item); }
        }
    }

    private static void ScanWord(object app, List<DocEntry> docs)
    {
        dynamic wd = app;
        int count = Convert.ToInt32(wd.Documents.Count);
        for (int i = 1; i <= count; i++)
        {
            object? item = null;
            try
            {
                item = wd.Documents.Item(i);
                dynamic doc = item;
                AddDoc(docs, OfficeApp.Word, TryFullName(doc));
            }
            catch { }
            finally { Release(item); }
        }
    }

    private static void ScanPowerPoint(object app, List<DocEntry> docs)
    {
        dynamic pp = app;
        int count = Convert.ToInt32(pp.Presentations.Count);
        for (int i = 1; i <= count; i++)
        {
            object? item = null;
            try
            {
                item = pp.Presentations.Item(i);
                dynamic pres = item;
                AddDoc(docs, OfficeApp.PowerPoint, TryFullName(pres));
            }
            catch { }
            finally { Release(item); }
        }
    }

    private static void AddDoc(List<DocEntry> docs, OfficeApp app, string? fullName)
    {
        if (!IsSaved(fullName)) return;
        if (docs.Any(d => d.App == app && string.Equals(d.FullName, fullName, StringComparison.OrdinalIgnoreCase))) return;
        docs.Add(new DocEntry(app, fullName!));
    }

    // -------------------------------------------------------------- unlock

    private static void UnlockExcel(object app, string? outputDir, List<UnlockResult> results, Action<UnlockResult>? progress, HashSet<string>? only)
    {
        dynamic xl = app;
        int count = Convert.ToInt32(xl.Workbooks.Count);
        for (int i = 1; i <= count; i++)
        {
            object? item = null;
            try
            {
                item = xl.Workbooks.Item(i);
                dynamic wb = item;
                if (IsExcelAddin(wb)) continue;

                string? src = TryFullName(wb);
                if (!IsSaved(src)) continue;
                if (!IsRequested(src, only)) continue;

                var result = new UnlockResult { App = OfficeApp.Excel, Source = src! };
                string temp = TempFile();
                try
                {
                    wb.SaveCopyAs(temp);
                    EnsureClean(temp);

                    string ext = Path.GetExtension(src!);
                    if (string.IsNullOrEmpty(ext)) ext = ".xlsx";
                    string outPath = OutputPath(src!, ext, outputDir);
                    File.Copy(temp, outPath, true);

                    result.Success = true;
                    result.Output = outPath;
                    result.Message = "Đã lưu bản mở khóa";
                }
                catch (Exception ex)
                {
                    result.Message = Describe(ex);
                }
                finally
                {
                    TryDelete(temp);
                }

                Report(results, progress, result);
            }
            catch (Exception ex)
            {
                Report(results, progress, new UnlockResult { App = OfficeApp.Excel, Message = "Lỗi: " + Describe(ex) });
            }
            finally { Release(item); }
        }
    }

    private static void UnlockPowerPoint(object app, string? outputDir, List<UnlockResult> results, Action<UnlockResult>? progress, HashSet<string>? only)
    {
        dynamic pp = app;
        int count = Convert.ToInt32(pp.Presentations.Count);
        for (int i = 1; i <= count; i++)
        {
            object? item = null;
            try
            {
                item = pp.Presentations.Item(i);
                dynamic pres = item;

                string? src = TryFullName(pres);
                if (!IsSaved(src)) continue;
                if (!IsRequested(src, only)) continue;

                var result = new UnlockResult { App = OfficeApp.PowerPoint, Source = src! };
                string temp = TempFile();
                try
                {
                    string ext = Path.GetExtension(src!);
                    if (string.IsNullOrEmpty(ext)) ext = ".pptx";
                    pres.SaveCopyAs(temp, PptFormat(ext));
                    EnsureClean(temp);

                    string outPath = OutputPath(src!, ext, outputDir);
                    File.Copy(temp, outPath, true);

                    result.Success = true;
                    result.Output = outPath;
                    result.Message = "Đã lưu bản mở khóa";
                }
                catch (Exception ex)
                {
                    result.Message = Describe(ex);
                }
                finally
                {
                    TryDelete(temp);
                }

                Report(results, progress, result);
            }
            catch (Exception ex)
            {
                Report(results, progress, new UnlockResult { App = OfficeApp.PowerPoint, Message = "Lỗi: " + Describe(ex) });
            }
            finally { Release(item); }
        }
    }

    private static void UnlockWord(object app, string? outputDir, List<UnlockResult> results, Action<UnlockResult>? progress, HashSet<string>? only)
    {
        dynamic wd = app;
        int count = Convert.ToInt32(wd.Documents.Count);
        for (int i = 1; i <= count; i++)
        {
            object? item = null;
            try
            {
                item = wd.Documents.Item(i);
                dynamic doc = item;

                string? src = TryFullName(doc);
                if (!IsSaved(src)) continue;
                if (!IsRequested(src, only)) continue;

                var result = new UnlockResult { App = OfficeApp.Word, Source = src! };
                string temp = TempFile();
                try
                {
                    string flatXml = (string)doc.WordOpenXML;
                    string ext = FlatOpcConverter.ConvertToPackage(flatXml, temp);
                    EnsureClean(temp);

                    string outPath = OutputPath(src!, ext, outputDir);
                    File.Copy(temp, outPath, true);

                    result.Success = true;
                    result.Output = outPath;
                    result.Message = "Đã dựng lại bản mở khóa";
                }
                catch (Exception ex)
                {
                    result.Message = Describe(ex);
                }
                finally
                {
                    TryDelete(temp);
                }

                Report(results, progress, result);
            }
            catch (Exception ex)
            {
                Report(results, progress, new UnlockResult { App = OfficeApp.Word, Message = "Lỗi: " + Describe(ex) });
            }
            finally { Release(item); }
        }
    }

    private static void Report(List<UnlockResult> results, Action<UnlockResult>? progress, UnlockResult result)
    {
        results.Add(result);
        progress?.Invoke(result);
    }

    // ------------------------------------------------------------- helpers

    private static bool IsExcelAddin(dynamic workbook)
    {
        try { return Convert.ToBoolean(workbook.IsAddin); }
        catch { return false; }
    }

    private static string? TryFullName(dynamic item)
    {
        try { return (string?)item.FullName; }
        catch { return null; }
    }

    private static bool IsSaved(string? path)
    {
        return !string.IsNullOrWhiteSpace(path)
               && Path.IsPathRooted(path)
               && File.Exists(path);
    }

    private static bool IsRequested(string? path, HashSet<string>? only)
    {
        if (only is null) return true;
        if (string.IsNullOrWhiteSpace(path)) return false;
        try { return only.Contains(Path.GetFullPath(path)); }
        catch { return false; }
    }

    private static string TempFile()
    {
        return Path.Combine(Path.GetTempPath(), "fasoodrm_" + Guid.NewGuid().ToString("N") + ".bin");
    }

    private static string OutputPath(string source, string ext, string? outputDir)
    {
        string dir = outputDir ?? Path.GetDirectoryName(source) ?? Path.GetTempPath();
        Directory.CreateDirectory(dir);

        if (!ext.StartsWith('.')) ext = "." + ext;
        string name = Path.GetFileNameWithoutExtension(source) + "_unlocked";
        string candidate = Path.Combine(dir, name + ext);

        if (string.Equals(Path.GetFullPath(candidate), Path.GetFullPath(source), StringComparison.OrdinalIgnoreCase))
            candidate = Path.Combine(dir, name + "_2" + ext);

        return candidate;
    }

    private static int PptFormat(string ext)
    {
        return ext.ToLowerInvariant() switch
        {
            ".pptx" => 24, // ppSaveAsOpenXMLPresentation
            ".pptm" => 25, // ppSaveAsOpenXMLPresentationMacroEnabled
            ".potx" => 26, // ppSaveAsOpenXMLTemplate
            ".potm" => 27, // ppSaveAsOpenXMLTemplateMacroEnabled
            ".ppsx" => 28, // ppSaveAsOpenXMLShow
            ".ppsm" => 29, // ppSaveAsOpenXMLShowMacroEnabled
            ".ppt" => 1,   // ppSaveAsPresentation
            ".pps" => 7,   // ppSaveAsShow
            ".pot" => 5,   // ppSaveAsTemplate
            _ => 24,
        };
    }

    private static void EnsureClean(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        Span<byte> head = stackalloc byte[8];
        int read = stream.Read(head);
        if (read < 2) throw new InvalidDataException("Tệp xuất ra bị rỗng.");

        if (head[0] == (byte)'P' && head[1] == (byte)'K') return; // OOXML package
        if (read >= 4 && head[0] == 0xD0 && head[1] == 0xCF && head[2] == 0x11 && head[3] == 0xE0) return; // OLE (xls/ppt)

        if (read >= 8 && head[0] == 0x9B && head[1] == 0x20
            && head[2] == (byte)'D' && head[3] == (byte)'R' && head[4] == (byte)'M'
            && head[5] == (byte)'O' && head[6] == (byte)'N' && head[7] == (byte)'E')
        {
            throw new InvalidDataException("Tệp xuất ra vẫn còn bị DRM (Fasoo).");
        }

        throw new InvalidDataException("Tệp xuất ra không phải gói Office hợp lệ.");
    }

    private static void TryDelete(string path)
    {
        try { if (File.Exists(path)) File.Delete(path); } catch { }
    }

    public static string Describe(Exception ex)
    {
        return ex switch
        {
            UnauthorizedAccessException => "Không có quyền ghi tệp hoặc thư mục.",
            InvalidDataException ide => ide.Message,
            IOException io => "Lỗi tệp: " + io.Message,
            COMException com => $"Lỗi Office (0x{com.HResult:X8}): {com.Message}",
            _ => ex.Message,
        };
    }
}
