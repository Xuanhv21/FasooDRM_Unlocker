# Fasoo DRM Unlocker

Ứng dụng WPF (.NET 9) mở khóa tài liệu Word / Excel / PowerPoint bị Fasoo DRM.
Phần xử lý Office/Fasoo được tách thành **class library** `FasooDRM.Core`; app WPF
chỉ còn giao diện và gọi thư viện này.

Dữ liệu chỉ xử lý trên máy, không upload, không sửa file gốc.

## Cách dùng

1. Chạy `FasooDRM_Unlocker.exe`.
2. Bấm **Chọn file...** và chọn một hoặc nhiều file Word / Excel / PowerPoint.
3. Bấm **MỞ KHÓA**. Chương trình mới mở các file đã chọn bằng Office,
   chờ tài liệu nạp xong rồi xuất bản không DRM.
4. File kết quả `<tên>_unlocked.<ext>` nằm cùng thư mục với file gốc.
5. Bấm **Mở thư mục** ở dòng tương ứng để mở Explorer và chọn sẵn file kết quả.

Chương trình **không tự mở file `_unlocked`** sau khi xử lý.

- Nếu file đã được mở sẵn trong Office, chương trình dùng luôn tài liệu đó.
- Nút **Quét lại** thêm các tài liệu đang mở vào danh sách.
- Chỉ file đã lưu ra đĩa mới được xử lý; file chưa save bị bỏ qua.

Fasoo chặn Office mở file bằng COM, nên chương trình mở file qua shell
(Windows) rồi gắn vào Office đang chạy để xuất bản.

## Dòng lệnh

```text
FasooDRM_Unlocker.exe --auto
FasooDRM_Unlocker.exe --auto --output "D:\KetQua"
```

`--auto` mở khóa tất cả tài liệu đang mở. Log: `%TEMP%\fasoodrm_unlocker.log`.

## Cấu trúc

- `FasooDRM.Core/` — class library chứa toàn bộ code mở khóa Fasoo:
  - `OfficeUnlocker.cs` — quét, gắn Word/Excel/PowerPoint qua ROT, mở file qua
    shell, chờ tài liệu nạp, xuất bản không DRM. API chính: `UnlockPaths`,
    `Scan`, `UnlockAll`, `UnlockFiles`, `AppForPath`.
  - `FlatOpcConverter.cs` — chuyển `WordOpenXML` (Flat OPC) thành `.docx/.docm`.
- `FasooDRM_Unlocker/` — app WPF:
  - `MainWindow.xaml` / `MainWindow.xaml.cs` — giao diện, chọn file, hiển thị
    trạng thái, nút mở thư mục; gọi `OfficeUnlocker.UnlockPaths`.
  - `AutoRunner.cs` — chế độ dòng lệnh `--auto`.
  - `DocumentRow.cs` — dữ liệu hiển thị trên bảng.

App tham chiếu thư viện qua `ProjectReference` trong
`FasooDRM_Unlocker/FasooDRM_Unlocker.csproj`.

## Dùng thư viện từ chương trình khác

Thêm reference tới `FasooDRM.Core.csproj` (hoặc `FasooDRM.Core.dll`) rồi:

```csharp
using FasooDRM.Core;

// API tổng hợp: tự mở file nếu chưa mở, chờ Office, chỉ mở khóa file được chọn.
List<UnlockResult> results = OfficeUnlocker.UnlockPaths(
    new[] { @"D:\TaiLieu.xlsx" },
    status: Console.WriteLine);

// Các API mức thấp:
List<DocEntry> open = OfficeUnlocker.Scan(out List<string> notes);
List<UnlockResult> all = OfficeUnlocker.UnlockAll();
OfficeUnlocker.UnlockFiles(new[] { @"D:\TaiLieu.xlsx" });
```

## Build

```powershell
dotnet build FasooDRM_Unlocker.slnx -c Release
```

Publish bản self-contained, single-file:

```powershell
dotnet publish FasooDRM_Unlocker/FasooDRM_Unlocker.csproj -c Release -r win-x64 `
  --self-contained true -p:PublishSingleFile=true `
  -p:IncludeNativeLibrariesForSelfExtract=true -o publish
```

Bản publish không cần cài .NET runtime trên máy đích. `FasooDRM.Core.dll`
được nhúng vào file exe single-file.

Không bật `EnableCompressionInSingleFile` trên máy có Fasoo DRM / ESET: bản nén
có thể bị treo ngay khi khởi động (đã gặp thực tế trên máy này). Bản không nén
khoảng 125 MB và khởi động bình thường.

## Kỹ thuật

- Kết nối Office đang mở bằng `GetActiveObject` (ROT), không dùng `Open`.
- Excel: `Workbook.SaveCopyAs`.
- PowerPoint: `Presentation.SaveCopyAs` với định dạng OOXML tương ứng.
- Word: đọc `Document.WordOpenXML` rồi dựng lại gói `.docx` bằng
  `System.IO.Compression`.
- Kiểm tra header file xuất ra: phải là `PK` (OOXML) hoặc OLE, không phải
  `? DRMONE` của Fasoo.
