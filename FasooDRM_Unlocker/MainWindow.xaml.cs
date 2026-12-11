using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Input;
using FasooDRM.Core;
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

        private void UnlockButton_Click(object sender, RoutedEventArgs e)
        {
            if (_busy) return;

            if (Documents.Count == 0)
            {
                MessageBox.Show(this,
                    "Không có tài liệu nào để mở khóa.\nHãy bấm \"Chọn file...\" hoặc mở file bằng Word / Excel / PowerPoint rồi bấm Quét lại.",
                    "Fasoo DRM Unlocker", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            var targets = Documents
                .Select(r => r.FullName)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            Log("Bắt đầu mở khóa...");
            BeginUnlock(() => OfficeUnlocker.UnlockPaths(targets, null, ReportProgress, ReportStatus));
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

        private void ReportStatus(string message)
        {
            if (string.IsNullOrEmpty(message)) return;
            Dispatcher.BeginInvoke(new Action(() =>
            {
                StatusText.Text = message;
                Log(message);
            }));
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
