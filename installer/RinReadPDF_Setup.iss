; =============================================================================
; BỘ CÀI ĐẶT CHUẨN WINDOWS 10/11 — RinReadPDF Pro v3.9 (Inno Setup 6)
; Copyright © Tiến Phạm - Ban Quản lý dự án ĐTXD công trình Nông nghiệp TP. Đồng Nai
; GitHub: https://github.com/duytien19952009-byte/RinReadPDF-Pro
; =============================================================================
#define MyAppName "RinReadPDF Pro"
#define MyAppVersion "3.9"
#define MyAppPublisher "Tiến Phạm - BQLDA Nông nghiệp TP. Đồng Nai"
#define MyAppURL "https://github.com/duytien19952009-byte/RinReadPDF-Pro"
#define MyAppExeName "RinReadPDF.exe"
#define MyProgId "RinReadPDF.Document"
#define MyRegAppKey "RinReadPDF"

[Setup]
AppId={{8F9B3C21-7A4D-4E81-B123-RINREADPDF39}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} v{#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
AppSupportURL={#MyAppURL}
AppUpdatesURL={#MyAppURL}/releases
DefaultDirName={autopf}\RinReadPDF
DefaultGroupName={#MyAppName}
OutputDir=..\dist
OutputBaseFilename=Setup_RinReadPDF_Pro_v{#MyAppVersion}
SetupIconFile=..\assets\rinreadpdf_logo.ico
WizardImageFile=..\assets\wizard_banner.bmp
WizardSmallImageFile=..\assets\wizard_small.bmp
LicenseFile=..\LICENSE.txt
InfoAfterFile=..\HuongDan_CaiDat.txt
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName} v{#MyAppVersion}
Compression=lzma2/max
SolidCompression=yes
ChangesAssociations=yes
PrivilegesRequired=admin
CloseApplications=force
RestartApplications=no
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
WizardStyle=modern

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Tạo biểu tượng RinReadPDF Pro ngoài màn hình Desktop"; GroupDescription: "Biểu tượng ứng dụng:"
Name: "assocpdf"; Description: "Đăng ký RinReadPDF Pro vào Windows Default Apps (mở mặc định tệp .PDF & menu chuột phải)"; GroupDescription: "Liên kết tệp PDF:"

[Files]
; Toàn bộ tệp thực thi & thư mục thư viện lõi (_internal) đã đóng gói bởi PyInstaller (--onedir khởi chạy siêu nhanh!)
Source: "..\build_stage\RinReadPDF\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
; Thư mục tài nguyên (Logo, Icon, Công cụ Ký số, Hướng dẫn)
Source: "..\assets\rinreadpdf_logo.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\assets\*"; DestDir: "{app}\assets"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\tools\*"; DestDir: "{app}\tools"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\LICENSE.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\HuongDan_CaiDat.txt"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyAppExeName}"
Name: "{group}\Cài Driver Ký số USB Token - VGCA"; Filename: "{app}\tools\Tool_CaiDat_KySo_Token_VGCA.bat"; IconFilename: "{app}\{#MyAppExeName}"
Name: "{group}\Hướng dẫn sử dụng"; Filename: "{app}\HuongDan_CaiDat.txt"
Name: "{group}\Gỡ cài đặt {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Registry]
; 1. ProgID chính thức & Application metadata (HKLM - chuẩn Windows 10/11 Default Apps)
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}"; ValueType: string; ValueName: ""; ValueData: "Tài liệu PDF (RinReadPDF Pro)"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}"; ValueType: string; ValueName: "FriendlyTypeName"; ValueData: "Tài liệu PDF (RinReadPDF Pro)"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}"; ValueType: string; ValueName: "AppUserModelID"; ValueData: "TienPham.RinReadPDF.Pro"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\Application"; ValueType: string; ValueName: "ApplicationName"; ValueData: "RinReadPDF Pro"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\Application"; ValueType: string; ValueName: "ApplicationDescription"; ValueData: "Phần mềm đọc, chỉnh sửa, ký số & chuyển đổi PDF chuyên nghiệp"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\Application"; ValueType: string; ValueName: "ApplicationIcon"; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\shell\open"; ValueType: string; ValueName: ""; ValueData: "Mở bằng RinReadPDF Pro"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\shell\open"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#MyAppExeName}"" ""%1"""; Tasks: assocpdf

; 2. Open With & Menu chuột phải
Root: HKLM; Subkey: "Software\Classes\.pdf\OpenWithProgids"; ValueType: string; ValueName: "{#MyProgId}"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}"; ValueType: string; ValueName: "FriendlyAppName"; ValueData: "RinReadPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}\SupportedTypes"; ValueType: string; ValueName: ".pdf"; ValueData: ""; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#MyAppExeName}"" ""%1"""; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\RinReadPDF"; ValueType: string; ValueName: ""; ValueData: "Mở bằng RinReadPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\RinReadPDF"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\RinReadPDF\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#MyAppExeName}"" ""%1"""; Tasks: assocpdf

; 3. App Paths
Root: HKLM; Subkey: "Software\Microsoft\Windows\CurrentVersion\App Paths\{#MyAppExeName}"; ValueType: string; ValueName: ""; ValueData: "{app}\{#MyAppExeName}"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Microsoft\Windows\CurrentVersion\App Paths\{#MyAppExeName}"; ValueType: string; ValueName: "Path"; ValueData: "{app}"; Tasks: assocpdf

; 4. Capabilities & RegisteredApplications (HIỆN CHÍNH THỨC TRONG WINDOWS 11 DEFAULT APPS!)
Root: HKLM; Subkey: "Software\RinReadPDF\Capabilities"; ValueType: string; ValueName: "ApplicationName"; ValueData: "RinReadPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinReadPDF\Capabilities"; ValueType: string; ValueName: "ApplicationDescription"; ValueData: "Phần mềm đọc, chỉnh sửa, làm phẳng, ký số & chuyển đổi PDF chuyên nghiệp"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinReadPDF\Capabilities"; ValueType: string; ValueName: "ApplicationIcon"; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinReadPDF\Capabilities\FileAssociations"; ValueType: string; ValueName: ".pdf"; ValueData: "{#MyProgId}"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinReadPDF\Capabilities\MIMEAssociations"; ValueType: string; ValueName: "application/pdf"; ValueData: "{#MyProgId}"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RegisteredApplications"; ValueType: string; ValueName: "{#MyRegAppKey}"; ValueData: "Software\RinReadPDF\Capabilities"; Flags: uninsdeletevalue; Tasks: assocpdf

[Run]
Filename: "{app}\{#MyAppExeName}"; Parameters: "--open-default-apps"; Description: "Mở trang Windows Default Apps để chọn RinReadPDF Pro làm mặc định"; Flags: nowait postinstall skipifsilent unchecked
Filename: "{app}\{#MyAppExeName}"; Description: "Khởi chạy {#MyAppName} ngay sau khi cài đặt"; Flags: nowait postinstall skipifsilent
