# Fasoo DRM Unlocker

Ứng dụng WPF (.NET 9) mở khóa tài liệu Word / Excel / PowerPoint đang bị Fasoo DRM.
Chương trình chỉ xử lý các tài liệu **đang được mở sẵn** trong Office trên cùng máy,
không upload dữ liệu và không sửa file gốc.

## Cách dùng

1. Mở file cần mở khóa bằng Word / Excel / PowerPoint như bình thường.
2. Chạy `FasooDRM_Unlocker.exe`.
3. Bấm **Quét lại** nếu danh sách chưa hiện tài liệu.
4. Bấm **MỞ KHÓA TẤT CẢ**.
5. File kết quả `<tên>_unlocked.<ext>` nằm cùng thư mục với file gốc.

Lưu ý: Fasoo chặn Office mở file bằng COM, nên chương trình **không tự mở file**.
Bạn phải mở file bằng tay trước khi chạy.

## Dòng lệnh

```text
FasooDRM_Unlocker.exe --auto
FasooDRM_Unlocker.exe --auto --output "D:\KetQua"
```

Log của chế độ `--auto`: `%TEMP%\fasoodrm_unlocker.log`.

## Cấu trúc

- `MainWindow.xaml` / `MainWindow.xaml.cs` — giao diện WPF, quét và mở khóa.
- `OfficeUnlocker.cs` — gắn vào Word/Excel/PowerPoint đang chạy qua ROT,
  xuất bản không DRM.
- `FlatOpcConverter.cs` — chuyển `WordOpenXML` (Flat OPC) thành `.docx/.docm`.
- `AutoRunner.cs` — chế độ dòng lệnh `--auto`.
- `DocumentRow.cs` — dữ liệu hiển thị trên bảng.

## Build

```powershell
dotnet build -c Release
dotnet publish -c Release -r win-x64 --self-contained true `
  -p:PublishSingleFile=true `
  -p:IncludeNativeLibrariesForSelfExtract=true -o publish
```

Bản publish self-contained, không cần cài .NET runtime trên máy đích.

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
