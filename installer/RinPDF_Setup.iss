; =============================================================================
; BỘ CÀI ĐẶT CHUẨN WINDOWS 10/11 — RinPDF Pro (Inno Setup 6)
; Copyright © Tiến Phạm - Ban Quản lý dự án ĐTXD công trình Nông nghiệp TP. Đồng Nai
; GitHub: https://github.com/RinPT95/RinReadPDF-Pro
; =============================================================================
#define MyAppName "RinPDF Pro"
#ifndef MyAppVersion
  #define MyAppVersion "5.3.0"
#endif
#define MyAppPublisher "Tiến Phạm - BQLDA Nông nghiệp TP. Đồng Nai"
#define MyAppURL "https://github.com/RinPT95/RinReadPDF-Pro"
#define MyAppExeName "RinPDF.exe"
#define MyProgId "RinPDF.Document"
#define MyRegAppKey "RinPDF"

[Setup]
AppId={{8F9B3C21-7A4D-4E81-B123-RINPDF50}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} v{#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
AppSupportURL={#MyAppURL}
AppUpdatesURL={#MyAppURL}/releases
DefaultDirName={autopf}\RinPDF
DefaultGroupName={#MyAppName}
OutputDir=..\dist
OutputBaseFilename=Setup_RinPDF_Pro_v{#MyAppVersion}
SetupIconFile=..\assets\rinpdf_logo.ico
WizardImageFile=..\assets\wizard_banner.bmp
WizardSmallImageFile=..\assets\wizard_small.bmp
LicenseFile=..\LICENSE.txt
InfoAfterFile=..\HuongDan_CaiDat.txt
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}
Compression=lzma2/max
SolidCompression=yes
ChangesAssociations=yes
PrivilegesRequired=admin
CloseApplications=force
CloseApplicationsFilter=*.exe
RestartApplications=no
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
WizardStyle=modern

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Tạo biểu tượng RinPDF Pro ngoài màn hình Desktop"; GroupDescription: "Biểu tượng ứng dụng:"
Name: "assocpdf"; Description: "Đăng ký RinPDF Pro vào Windows Default Apps (mở mặc định tệp .PDF & menu chuột phải)"; GroupDescription: "Liên kết tệp PDF:"

[InstallDelete]
; Dọn gọn lối tắt cũ nếu máy từng cài tên cũ RinReadPDF
Type: files; Name: "{autodesktop}\RinReadPDF Pro.lnk"
Type: files; Name: "{userdesktop}\RinReadPDF Pro.lnk"
; Xóa sạch lõi _internal cũ trước khi cài mới để chống lỗi lệch python311.dll khi nâng cấp
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "..\build_stage\RinPDF\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\assets\rinpdf_logo.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\assets\rinpdf_logo.png"; DestDir: "{app}"; Flags: ignoreversion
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
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}"; ValueType: string; ValueName: ""; ValueData: "Tài liệu PDF (RinPDF Pro)"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}"; ValueType: string; ValueName: "FriendlyTypeName"; ValueData: "Tài liệu PDF (RinPDF Pro)"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}"; ValueType: string; ValueName: "AppUserModelID"; ValueData: "TienPham.RinPDF.Pro"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\Application"; ValueType: string; ValueName: "ApplicationName"; ValueData: "RinPDF Pro"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\Application"; ValueType: string; ValueName: "ApplicationDescription"; ValueData: "Phần mềm đọc, chỉnh sửa, ký số & chuyển đổi PDF chuyên nghiệp"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\Application"; ValueType: string; ValueName: "ApplicationIcon"; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\shell\open"; ValueType: string; ValueName: ""; ValueData: "Mở bằng RinPDF Pro"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\shell\open"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#MyAppExeName}"" ""%1"""; Tasks: assocpdf

; 2. Open With & Menu chuột phải
Root: HKLM; Subkey: "Software\Classes\.pdf\OpenWithProgids"; ValueType: string; ValueName: "{#MyProgId}"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}"; ValueType: string; ValueName: "FriendlyAppName"; ValueData: "RinPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}\SupportedTypes"; ValueType: string; ValueName: ".pdf"; ValueData: ""; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#MyAppExeName}"" ""%1"""; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\RinPDF"; ValueType: string; ValueName: ""; ValueData: "Mở bằng RinPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\RinPDF"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\RinPDF\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#MyAppExeName}"" ""%1"""; Tasks: assocpdf

; 3. App Paths
Root: HKLM; Subkey: "Software\Microsoft\Windows\CurrentVersion\App Paths\{#MyAppExeName}"; ValueType: string; ValueName: ""; ValueData: "{app}\{#MyAppExeName}"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Microsoft\Windows\CurrentVersion\App Paths\{#MyAppExeName}"; ValueType: string; ValueName: "Path"; ValueData: "{app}"; Tasks: assocpdf

; 4. Capabilities & RegisteredApplications (HIỆN CHÍNH THỨC TRONG WINDOWS 11 DEFAULT APPS!)
Root: HKLM; Subkey: "Software\RinPDF\Capabilities"; ValueType: string; ValueName: "ApplicationName"; ValueData: "RinPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinPDF\Capabilities"; ValueType: string; ValueName: "ApplicationDescription"; ValueData: "Phần mềm đọc, chỉnh sửa, làm phẳng, ký số & chuyển đổi PDF chuyên nghiệp"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinPDF\Capabilities"; ValueType: string; ValueName: "ApplicationIcon"; ValueData: "{app}\{#MyAppExeName},0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinPDF\Capabilities\FileAssociations"; ValueType: string; ValueName: ".pdf"; ValueData: "{#MyProgId}"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinPDF\Capabilities\MIMEAssociations"; ValueType: string; ValueName: "application/pdf"; ValueData: "{#MyProgId}"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RegisteredApplications"; ValueType: string; ValueName: "{#MyRegAppKey}"; ValueData: "Software\RinPDF\Capabilities"; Flags: uninsdeletevalue; Tasks: assocpdf

[Run]
Filename: "{app}\{#MyAppExeName}"; Parameters: "--open-default-apps"; Description: "Mở trang Windows Default Apps để chọn RinPDF Pro làm mặc định"; Flags: nowait postinstall skipifsilent unchecked
Filename: "{app}\{#MyAppExeName}"; Description: "Khởi chạy {#MyAppName} ngay sau khi cài đặt"; Flags: nowait postinstall skipifsilent
; Tự động mở lại RinPDF Pro sau khi chạy Cập nhật 1-Click im lặng (/SILENT) từ trong phần mềm
Filename: "{app}\{#MyAppExeName}"; Flags: nowait skipifnotsilent
[Code]
procedure RemoveLegacyInstallAndDuplicates();
var
  ResCode: Integer;
  UninstExe: String;
  LocalDir: String;
  LocalUninst: String;
begin
  // 1. Tắt sạch tiến trình RinPDF đang chạy ngầm trước khi gỡ bản cũ
  Exec(ExpandConstant('{sys}\taskkill.exe'), '/F /IM RinPDF.exe', '', SW_HIDE, ewWaitUntilTerminated, ResCode);
  Exec(ExpandConstant('{sys}\taskkill.exe'), '/F /IM RinReadPDF.exe', '', SW_HIDE, ewWaitUntilTerminated, ResCode);
  Sleep(350);

  // 2. Gỡ bỏ mục Uninstall trùng lặp do bản đăng ký nhanh cũ tạo ra (HKCU & HKLM)
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Microsoft\Windows\CurrentVersion\Uninstall\RinPDF');
  RegDeleteKeyIncludingSubkeys(HKLM, 'Software\Microsoft\Windows\CurrentVersion\Uninstall\RinPDF');

  // 3. Nếu có bản cài đặt cũ ở HKCU hoặc %LOCALAPPDATA%\RinPDF -> gỡ im lặng & dọn sạch để không tồn tại 2 bản song song!
  if RegQueryStringValue(HKCU, 'Software\Microsoft\Windows\CurrentVersion\Uninstall\{8F9B3C21-7A4D-4E81-B123-RINPDF50}_is1', 'UninstallString', UninstExe) then
  begin
    UninstExe := RemoveQuotes(UninstExe);
    if FileExists(UninstExe) then
      Exec(UninstExe, '/VERYSILENT /NORESTART /SUPPRESSMSGBOXES', '', SW_HIDE, ewWaitUntilTerminated, ResCode);
  end;

  LocalDir := ExpandConstant('{localappdata}\RinPDF');
  LocalUninst := LocalDir + '\unins000.exe';
  if FileExists(LocalUninst) then
    Exec(LocalUninst, '/VERYSILENT /NORESTART /SUPPRESSMSGBOXES', '', SW_HIDE, ewWaitUntilTerminated, ResCode);

  if FileExists(LocalDir + '\RinPDF.exe') then
    DeleteFile(LocalDir + '\RinPDF.exe');
  if DirExists(LocalDir + '\_internal') then
    DelTree(LocalDir + '\_internal', True, True, True);

  // 4. Nếu có bản Inno Setup cũ trong HKLM ở đường dẫn khác -> gỡ sạch trước khi ghi bản mới
  if RegQueryStringValue(HKLM, 'Software\Microsoft\Windows\CurrentVersion\Uninstall\{8F9B3C21-7A4D-4E81-B123-RINPDF50}_is1', 'UninstallString', UninstExe) then
  begin
    UninstExe := RemoveQuotes(UninstExe);
    if FileExists(UninstExe) and (CompareText(ExtractFileDir(UninstExe), ExpandConstant('{app}')) <> 0) then
      Exec(UninstExe, '/VERYSILENT /NORESTART /SUPPRESSMSGBOXES', '', SW_HIDE, ewWaitUntilTerminated, ResCode);
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssInstall then
  begin
    RemoveLegacyInstallAndDuplicates();
  end;
end;
