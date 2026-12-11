using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Input;
using Microsoft.Win32;

namespace FasooDRM_Unlocker
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        private const string OfficeFileFilter =
            "Tài liệu Office (*.docx;*.docm;*.doc;*.xlsx;*.xlsm;*.xls;*.pptx;*.pptm;*.ppt)" +
            "|*.docx;*.docm;*.doc;*.xlsx;*.xlsm;*.xls;*.pptx;*.pptm;*.ppt" +
            "|Tất cả file (*.*)|*.*";

        private bool _busy;

        public ObservableCollection<DocumentRow> Documents { get; } = new();

        public MainWindow()
        {
            InitializeComponent();
            DocumentsGrid.ItemsSource = Documents;
            UnlockButton.IsEnabled = false;
            Loaded += (_, _) => ScanDocuments();
        }

        private void ScanButton_Click(object sender, RoutedEventArgs e)
        {
            if (_busy) return;
            ScanDocuments();
            UpdateActions();
        }

        private void PickButton_Click(object sender, RoutedEventArgs e)
        {
            if (_busy) return;

            var dialog = new OpenFileDialog
            {
                Title = "Chọn file cần mở khóa",
                Filter = OfficeFileFilter,
                Multiselect = true,
                CheckFileExists = true,
            };

            if (dialog.ShowDialog(this) != true) return;

            var selected = dialog.FileNames
                .Where(File.Exists)
                .Select(f => Path.GetFullPath(f))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            int added = 0;
            foreach (string file in selected)
            {
                if (OfficeUnlocker.AppForPath(file) is null)
                {
                    Log("[LỖI] " + Path.GetFileName(file) + ": định dạng không được hỗ trợ.");
                    continue;
                }

                if (FindRow(file) is not null) continue;

                Documents.Add(new DocumentRow(file));
                added++;
            }

            if (added > 0)
            {
                StatusText.Text = $"Đã nạp {added} file. Bấm MỞ KHÓA để xử lý.";
                Log($"Đã nạp {added} file vào danh sách. File sẽ chỉ được mở khi bấm MỞ KHÓA.");
            }
            else if (selected.Count > 0)
            {
                StatusText.Text = "Các file đã có trong danh sách.";
                Log("Các file được chọn đã có trong danh sách.");
            }
            else
            {
                StatusText.Text = "Không có file Office nào được chọn.";
            }

            UpdateActions();
        }

        private async void UnlockButton_Click(object sender, RoutedEventArgs e)
        {
            if (_busy) return;

            var targets = Documents
                .Where(r => File.Exists(r.FullName))
                .Select(r => r.FullName)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (targets.Count == 0)
            {
                MessageBox.Show(this,
                    "Không có tài liệu nào để mở khóa.\nHãy bấm \"Chọn file...\" hoặc mở file bằng Word / Excel / PowerPoint rồi bấm Quét lại.",
                    "Fasoo DRM Unlocker", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            _busy = true;
            SetBusy(true);
            Log("Bắt đầu mở khóa...");

            try
            {
                List<DocEntry> openDocs = OfficeUnlocker.Scan(out _);
                var openPaths = new HashSet<string>(
                    openDocs.Select(d => d.FullName), StringComparer.OrdinalIgnoreCase);
                var toLaunch = targets.Where(f => !openPaths.Contains(f)).ToList();

                foreach (string file in toLaunch)
                {
                    DocumentRow? row = FindRow(file);
                    if (row is not null) row.Status = "Đang mở...";

                    try
                    {
                        // Fasoo blocks COM Open, so the document is opened through
                        // the shell and then discovered again in the ROT.
                        Process.Start(new ProcessStartInfo(file) { UseShellExecute = true });
                        Log("Đang mở: " + Path.GetFileName(file));
                    }
                    catch (Exception ex)
                    {
                        if (row is not null) row.Status = "Lỗi: không mở được file";
                        Log("[LỖI] Không mở được " + Path.GetFileName(file) + ": " + OfficeUnlocker.Describe(ex));
                    }
                }

                HashSet<string> found;
                if (toLaunch.Count == 0)
                {
                    found = new HashSet<string>(targets, StringComparer.OrdinalIgnoreCase);
                }
                else
                {
                    StatusText.Text = "Đang chờ Office mở tài liệu...";
                    found = await WaitForFilesAsync(targets);
                    ScanDocuments();
                }

                var ready = targets.Where(found.Contains).ToList();
                foreach (string file in targets.Where(f => !found.Contains(f)))
                {
                    DocumentRow? row = FindRow(file);
                    if (row is not null) row.Status = "Lỗi: không mở được tài liệu";
                    Log("[LỖI] Không thấy tài liệu mở: " + Path.GetFileName(file) +
                        " (Office có thể đang hiện hộp thoại).");
                }

                if (ready.Count == 0)
                {
                    _busy = false;
                    SetBusy(false);
                    StatusText.Text = "Không mở được tài liệu nào.";
                    MessageBox.Show(this,
                        "Không mở được tài liệu nào trong Office.\nHãy kiểm tra Office đang chạy rồi thử lại.",
                        "Fasoo DRM Unlocker", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                if (ready.Count < targets.Count)
                    Log($"{ready.Count}/{targets.Count} file đã mở, chỉ mở khóa các file này.");

                BeginUnlock(() => OfficeUnlocker.UnlockFiles(ready, null, ReportProgress));
            }
            catch (Exception ex)
            {
                _busy = false;
                SetBusy(false);
                Log("Lỗi: " + OfficeUnlocker.Describe(ex));
                MessageBox.Show(this, "Không thể mở khóa:\n" + OfficeUnlocker.Describe(ex),
                    "Fasoo DRM Unlocker", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private async Task<HashSet<string>> WaitForFilesAsync(IReadOnlyCollection<string> files)
        {
            var wanted = new HashSet<string>(files, StringComparer.OrdinalIgnoreCase);
            var found = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            DateTime deadline = DateTime.UtcNow.AddSeconds(60);
            int lastCount = -1;

            while (DateTime.UtcNow < deadline)
            {
                try
                {
                    List<DocEntry> docs = OfficeUnlocker.Scan(out _);
                    found.Clear();
                    foreach (DocEntry doc in docs)
                    {
                        string full;
                        try { full = Path.GetFullPath(doc.FullName); }
                        catch { continue; }
                        if (wanted.Contains(full)) found.Add(full);
                    }

                    if (found.Count != lastCount)
                    {
                        lastCount = found.Count;
                        StatusText.Text = $"Đang mở tài liệu... ({found.Count}/{wanted.Count})";
                    }

                    if (found.Count == wanted.Count) break;
                }
                catch
                {
                    // Office can be busy while starting; try again.
                }

                await Task.Delay(800);
            }

            return found;
        }

        /// <summary>
        /// Adds every saved document that is currently open in Office to the
        /// list. Rows that were loaded with "Chọn file..." are kept.
        /// </summary>
        private void ScanDocuments()
        {
            try
            {
                List<DocEntry> docs = OfficeUnlocker.Scan(out List<string> notes);
                int added = 0;
                foreach (DocEntry doc in docs)
                {
                    if (FindRow(doc.FullName) is not null) continue;
                    Documents.Add(new DocumentRow(doc));
                    added++;
                }

                if (docs.Count == 0)
                {
                    StatusText.Text = Documents.Count == 0
                        ? "Chưa có tài liệu. Bấm \"Chọn file...\" để nạp file."
                        : $"Đã nạp {Documents.Count} file.";
                }
                else
                {
                    StatusText.Text = added > 0
                        ? $"Tìm thấy {docs.Count} tài liệu đang mở."
                        : $"Có {docs.Count} tài liệu đang mở.";
                }

                if (added > 0)
                    Log($"Đã thêm {added} tài liệu đang mở vào danh sách.");

                foreach (string note in notes)
                    Log("! " + note);
            }
            catch (Exception ex)
            {
                StatusText.Text = "Lỗi khi quét.";
                Log("Lỗi khi quét: " + OfficeUnlocker.Describe(ex));
            }

            UpdateActions();
        }

        private void BeginUnlock(Func<List<UnlockResult>> work)
        {
            _busy = true;
            SetBusy(true);

            var worker = new Thread(() =>
            {
                List<UnlockResult> results;
                try
                {
                    results = work();
                }
                catch (Exception ex)
                {
                    results = new List<UnlockResult>
                    {
                        new() { Success = false, Message = OfficeUnlocker.Describe(ex) },
                    };
                    Dispatcher.BeginInvoke(new Action(() => Log("Lỗi: " + OfficeUnlocker.Describe(ex))));
                }

                Dispatcher.BeginInvoke(new Action(() => FinishUnlock(results)));
            })
            {
                IsBackground = true,
                Name = "Fasoo DRM unlock worker",
            };
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
        }

        private void ReportProgress(UnlockResult result)
        {
            Dispatcher.BeginInvoke(new Action(() => ApplyResult(result)));
        }

        private void ApplyResult(UnlockResult result)
        {
            DocumentRow? row = FindRow(result.Source);
            if (row is not null)
            {
                row.Status = result.Success
                    ? "Đã lưu: " + Path.GetFileName(result.Output)
                    : "Lỗi: " + Shorten(result.Message, 42);

                if (result.Success)
                    row.OutputPath = result.Output;
            }

            if (result.Success)
                Log($"[OK] {result.AppName}: {Path.GetFileName(result.Source)} → {Path.GetFileName(result.Output)}");
            else
                Log($"[LỖI] {result.AppName}: {(string.IsNullOrEmpty(result.Source) ? "" : Path.GetFileName(result.Source) + " - ")}{result.Message}");
        }

        private void FinishUnlock(List<UnlockResult> results)
        {
            int ok = results.Count(r => r.Success);
            int fail = results.Count - ok;

            _busy = false;
            SetBusy(false);

            if (results.Count == 0)
            {
                StatusText.Text = "Không có tài liệu nào để mở khóa.";
                Log("Không có tài liệu nào để mở khóa.");
                MessageBox.Show(this,
                    "Không có tài liệu nào đang mở để mở khóa.\nHãy bấm \"Chọn file...\" hoặc mở file bằng Word / Excel / PowerPoint rồi bấm Quét lại.",
                    "Fasoo DRM Unlocker", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            StatusText.Text = $"Hoàn tất: {ok} thành công, {fail} lỗi.";
            Log($"Hoàn tất: {ok} thành công, {fail} lỗi.");

            string message = $"Đã mở khóa {ok}/{results.Count} tài liệu.\n" +
                             "File _unlocked nằm cùng thư mục với file gốc.\n" +
                             "Bấm \"Mở thư mục\" trên từng dòng để xem file kết quả.";
            if (fail > 0) message += "\nXem nhật ký để biết chi tiết.";
            MessageBox.Show(this, message, "Fasoo DRM Unlocker", MessageBoxButton.OK,
                fail > 0 ? MessageBoxImage.Warning : MessageBoxImage.Information);
        }

        private void OpenFolderButton_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is not DocumentRow row) return;

            string path = row.OutputPath;
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                row.OutputPath = "";
                row.Status = "Chưa có file kết quả. Hãy mở khóa trước.";
                return;
            }

            try
            {
                // Do not open the unlocked document itself: only show it in Explorer.
                Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{path}\"")
                {
                    UseShellExecute = true,
                });
                Log("Mở thư mục chứa: " + Path.GetFileName(path));
            }
            catch (Exception ex)
            {
                Log("Lỗi mở thư mục: " + OfficeUnlocker.Describe(ex));
            }
        }

        private DocumentRow? FindRow(string source)
        {
            if (string.IsNullOrEmpty(source)) return null;
            foreach (DocumentRow row in Documents)
            {
                if (row.FullName.Equals(source, StringComparison.OrdinalIgnoreCase))
                    return row;
            }
            return null;
        }

        private void UpdateActions()
        {
            UnlockButton.IsEnabled = !_busy && Documents.Count > 0;
        }

        private void SetBusy(bool busy)
        {
            PickButton.IsEnabled = !busy;
            ScanButton.IsEnabled = !busy;
            UnlockButton.IsEnabled = !busy && Documents.Count > 0;
            Mouse.OverrideCursor = busy ? Cursors.Wait : null;
            if (busy) StatusText.Text = "Đang xử lý...";
        }

        private void Log(string message)
        {
            if (string.IsNullOrEmpty(message)) return;
            LogBox.AppendText($"[{DateTime.Now:HH:mm:ss}] {message}\r\n");
            LogBox.ScrollToEnd();
        }

        private static string Shorten(string text, int max)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return text.Length <= max ? text : text[..(max - 1)] + "…";
        }

        private void Window_Closing(object? sender, CancelEventArgs e)
        {
            if (!_busy) return;
            e.Cancel = true;
            MessageBox.Show(this, "Đang mở khóa, vui lòng đợi hoàn tất.",
                "Fasoo DRM Unlocker", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }
}
