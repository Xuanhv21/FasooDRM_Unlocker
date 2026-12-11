using System.ComponentModel;
using System.IO;
using FasooDRM.Core;

namespace FasooDRM_Unlocker;

public sealed class DocumentRow : INotifyPropertyChanged
{
    private string _status = "Chưa mở khóa";
    private string _outputPath = "";

    public DocumentRow(DocEntry entry)
        : this(entry.FullName, entry.AppName)
    {
    }

    public DocumentRow(string fullName, string? appName = null)
    {
        FullName = fullName;
        FileName = Path.GetFileName(fullName);
        AppName = appName ?? OfficeUnlocker.AppForPath(fullName) switch
        {
            OfficeApp.Excel => "Excel",
            OfficeApp.Word => "Word",
            OfficeApp.PowerPoint => "PowerPoint",
            _ => "",
        };
    }

    public string AppName { get; }
    public string FileName { get; }
    public string FullName { get; }

    public string Status
    {
        get => _status;
        set
        {
            if (_status == value) return;
            _status = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Status)));
        }
    }

    /// <summary>Path of the unlocked copy, set after a successful unlock.</summary>
    public string OutputPath
    {
        get => _outputPath;
        set
        {
            if (_outputPath == value) return;
            _outputPath = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(OutputPath)));
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(HasOutput)));
        }
    }

    public bool HasOutput => !string.IsNullOrEmpty(_outputPath) && File.Exists(_outputPath);

    public event PropertyChangedEventHandler? PropertyChanged;
}
