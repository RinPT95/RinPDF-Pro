; =============================================================================
; BỘ CÀI ĐẶT CHUẨN WINDOWS 10/11 — RinPDF Pro (Inno Setup 6)
; Copyright © Tiến Phạm - Ban QLDAĐTXDCTNN - TP.ĐN
; GitHub: https://github.com/RinPT95/RinPDF-Pro
; =============================================================================
#define MyAppName "RinPDF Pro"
#ifndef MyAppVersion
  #define MyAppVersion "5.5.3"
#endif
#define MyAppPublisher "Tiến Phạm - Ban QLDAĐTXDCTNN - TP.ĐN"
#define MyAppURL "https://github.com/RinPT95/RinPDF-Pro"
#define MyAppExeName "RinPDF.exe"
#define MyProgId "RinPDF.Document"
#define MyRegAppKey "RinPDF"
#define MyAppUserModelId "TienPham.RinPDF.Pro"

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
UninstallDisplayIcon={app}\rinpdf_logo.ico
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
Name: "assocpdf"; Description: "Đăng ký RinPDF Pro vào Windows Default Apps (mở trực tiếp tệp .PDF & menu chuột phải)"; GroupDescription: "Liên kết tệp PDF:"

[InstallDelete]
; Dọn gọn lối tắt cũ (cả RinReadPDF cũ lẫn lối tắt cấp User trỏ nhầm vào AppData\Local\RinPDF)
Type: files; Name: "{autodesktop}\RinReadPDF Pro.lnk"
Type: files; Name: "{userdesktop}\RinReadPDF Pro.lnk"
Type: files; Name: "{userdesktop}\RinPDF Pro.lnk"
Type: files; Name: "{userprograms}\RinPDF Pro.lnk"
; Xóa sạch lõi _internal cũ & bộ cài update tạm cũ trước khi cài mới để chống lỗi python311.dll và tiết kiệm ổ đĩa
Type: filesandordirs; Name: "{app}\_internal"
Type: filesandordirs; Name: "{localappdata}\Temp\RinPDF_Workspace\updates"
Type: files; Name: "{localappdata}\Temp\RinPDF_Workspace\rinpdf_logo*.ico"

[Files]
Source: "..\build_stage\RinPDF\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\assets\rinpdf_logo.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\assets\rinpdf_logo.png"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\assets\*"; DestDir: "{app}\assets"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\tools\*"; Excludes: "BoCai_KySo,BoCai_KySo\*"; DestDir: "{app}\tools"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\LICENSE.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\HuongDan_CaiDat.txt"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\rinpdf_logo.ico"; AppUserModelID: "{#MyAppUserModelId}"
Name: "{group}\Cài Driver Ký số USB Token - VGCA"; Filename: "{app}\tools\Tool_CaiDat_KySo_Token_VGCA.bat"; IconFilename: "{app}\rinpdf_logo.ico"
Name: "{group}\Hướng dẫn sử dụng"; Filename: "{app}\HuongDan_CaiDat.txt"
Name: "{group}\Gỡ cài đặt {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\rinpdf_logo.ico"; AppUserModelID: "{#MyAppUserModelId}"; Tasks: desktopicon

[Registry]
; 0. Đồng bộ AppUserModelID & Logo RP 3D mới trên Taskbar / Khay hệ thống Windows 10/11
Root: HKLM; Subkey: "Software\Classes\AppUserModelId\{#MyAppUserModelId}"; ValueType: string; ValueName: "DisplayName"; ValueData: "RinPDF Pro"; Flags: uninsdeletekey
Root: HKLM; Subkey: "Software\Classes\AppUserModelId\{#MyAppUserModelId}"; ValueType: string; ValueName: "IconUri"; ValueData: "{app}\rinpdf_logo.ico"
Root: HKLM; Subkey: "Software\Classes\AppUserModelId\{#MyAppUserModelId}"; ValueType: string; ValueName: "IconBackgroundColor"; ValueData: "000B0E14"
Root: HKCU; Subkey: "Software\Classes\AppUserModelId\{#MyAppUserModelId}"; ValueType: string; ValueName: "DisplayName"; ValueData: "RinPDF Pro"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\AppUserModelId\{#MyAppUserModelId}"; ValueType: string; ValueName: "IconUri"; ValueData: "{app}\rinpdf_logo.ico"

; 1. ProgID chính thức & Application metadata (HKLM - chuẩn Windows 10/11 Default Apps)
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}"; ValueType: string; ValueName: ""; ValueData: "Tài liệu PDF (RinPDF Pro)"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}"; ValueType: string; ValueName: "FriendlyTypeName"; ValueData: "Tài liệu PDF (RinPDF Pro)"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}"; ValueType: string; ValueName: "AppUserModelID"; ValueData: "{#MyAppUserModelId}"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: """{app}\rinpdf_logo.ico"",0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\Application"; ValueType: string; ValueName: "ApplicationName"; ValueData: "RinPDF Pro"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\Application"; ValueType: string; ValueName: "ApplicationDescription"; ValueData: "Phần mềm đọc, chỉnh sửa, ký số & chuyển đổi PDF chuyên nghiệp"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\Application"; ValueType: string; ValueName: "ApplicationIcon"; ValueData: """{app}\rinpdf_logo.ico"",0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\shell\open"; ValueType: string; ValueName: ""; ValueData: "Mở bằng RinPDF Pro"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\shell\open"; ValueType: string; ValueName: "Icon"; ValueData: """{app}\rinpdf_logo.ico"",0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\{#MyProgId}\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#MyAppExeName}"" ""%1"""; Tasks: assocpdf

; 2. Open With & Menu chuột phải
Root: HKLM; Subkey: "Software\Classes\.pdf\OpenWithProgids"; ValueType: string; ValueName: "{#MyProgId}"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}"; ValueType: string; ValueName: "FriendlyAppName"; ValueData: "RinPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: """{app}\rinpdf_logo.ico"",0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}\SupportedTypes"; ValueType: string; ValueName: ".pdf"; ValueData: ""; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\Applications\{#MyAppExeName}\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#MyAppExeName}"" ""%1"""; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\RinPDF"; ValueType: string; ValueName: ""; ValueData: "Mở bằng RinPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\RinPDF"; ValueType: string; ValueName: "Icon"; ValueData: """{app}\rinpdf_logo.ico"",0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Classes\SystemFileAssociations\.pdf\shell\RinPDF\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#MyAppExeName}"" ""%1"""; Tasks: assocpdf

; 3. App Paths
Root: HKLM; Subkey: "Software\Microsoft\Windows\CurrentVersion\App Paths\{#MyAppExeName}"; ValueType: string; ValueName: ""; ValueData: "{app}\{#MyAppExeName}"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\Microsoft\Windows\CurrentVersion\App Paths\{#MyAppExeName}"; ValueType: string; ValueName: "Path"; ValueData: "{app}"; Tasks: assocpdf

; 4. Capabilities & RegisteredApplications (HIỆN CHÍNH THỨC TRONG WINDOWS 11 DEFAULT APPS!)
Root: HKLM; Subkey: "Software\RinPDF"; Flags: uninsdeletekeyifempty; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinPDF\Capabilities"; ValueType: string; ValueName: "ApplicationName"; ValueData: "RinPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinPDF\Capabilities"; ValueType: string; ValueName: "ApplicationDescription"; ValueData: "Phần mềm đọc, chỉnh sửa, làm phẳng, ký số & chuyển đổi PDF chuyên nghiệp"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinPDF\Capabilities"; ValueType: string; ValueName: "ApplicationIcon"; ValueData: """{app}\rinpdf_logo.ico"",0"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinPDF\Capabilities\FileAssociations"; ValueType: string; ValueName: ".pdf"; ValueData: "{#MyProgId}"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RinPDF\Capabilities\MIMEAssociations"; ValueType: string; ValueName: "application/pdf"; ValueData: "{#MyProgId}"; Tasks: assocpdf
Root: HKLM; Subkey: "Software\RegisteredApplications"; ValueType: string; ValueName: "{#MyRegAppKey}"; ValueData: "Software\RinPDF\Capabilities"; Flags: uninsdeletevalue; Tasks: assocpdf

[Run]
Filename: "{app}\{#MyAppExeName}"; Parameters: "--open-default-apps"; Description: "Mở trang Windows Default Apps để chọn RinPDF Pro làm mặc định"; Flags: nowait postinstall skipifsilent unchecked runasoriginaluser
Filename: "{app}\{#MyAppExeName}"; Description: "Khởi chạy {#MyAppName} ngay sau khi cài đặt"; Flags: nowait postinstall skipifsilent runasoriginaluser
; Tự động mở lại RinPDF Pro sau khi chạy Cập nhật 1-Click im lặng (/SILENT) từ trong phần mềm
Filename: "{app}\{#MyAppExeName}"; Flags: nowait skipifnotsilent

[Code]
procedure RemoveLegacyInstallAndDuplicates();
var
  ResCode: Integer;
  UninstExe: String;
  LocalDir: String;
  LocalUninst: String;
  TempUpdDir: String;
begin
  // 1. Tắt sạch tiến trình RinPDF đang chạy ngầm trước khi gỡ bản cũ
  Exec(ExpandConstant('{sys}\taskkill.exe'), '/F /IM RinPDF.exe', '', SW_HIDE, ewWaitUntilTerminated, ResCode);
  Exec(ExpandConstant('{sys}\taskkill.exe'), '/F /IM RinReadPDF.exe', '', SW_HIDE, ewWaitUntilTerminated, ResCode);
  Sleep(400);

  // 2. XÓA TRIỆT ĐỂ các khóa liên kết cũ cấp HKCU (tránh HKCU đè lên HKLM trỏ vào AppData\Local\RinPDF\RinPDF.exe thiếu python311.dll!)
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Classes\RinPDF.Document');
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Classes\Applications\RinPDF.exe');
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Classes\SystemFileAssociations\.pdf\shell\RinPDF');
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Microsoft\Windows\CurrentVersion\App Paths\RinPDF.exe');
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\RinPDF');
  RegDeleteValue(HKCU, 'Software\RegisteredApplications', 'RinPDF');
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Microsoft\Windows\CurrentVersion\Uninstall\RinPDF');
  RegDeleteKeyIncludingSubkeys(HKLM, 'Software\Microsoft\Windows\CurrentVersion\Uninstall\RinPDF');

  // 3. Nếu có bản cài đặt cũ ở HKCU hoặc %LOCALAPPDATA%\RinPDF -> gỡ im lặng & dọn sạch (giữ lại WebView2Data & Output)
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
  if FileExists(LocalDir + '\unins000.exe') then
    DeleteFile(LocalDir + '\unins000.exe');
  if FileExists(LocalDir + '\unins000.dat') then
    DeleteFile(LocalDir + '\unins000.dat');
  if DirExists(LocalDir + '\_internal') then
    DelTree(LocalDir + '\_internal', True, True, True);
  if DirExists(LocalDir + '\assets') then
    DelTree(LocalDir + '\assets', True, True, True);
  if DirExists(LocalDir + '\tools') then
    DelTree(LocalDir + '\tools', True, True, True);

  // 4. Dọn sạch gói cài đặt cập nhật cũ đã tải về trong %TEMP%\RinPDF_Workspace\updates để không chiếm ổ đĩa lặp lại
  TempUpdDir := ExpandConstant('{localappdata}\Temp\RinPDF_Workspace\updates');
  if DirExists(TempUpdDir) then
    DelTree(TempUpdDir, True, True, True);

  // 5. Nếu có bản Inno Setup cũ trong HKLM ở đường dẫn khác -> gỡ sạch trước khi ghi bản mới
  if RegQueryStringValue(HKLM, 'Software\Microsoft\Windows\CurrentVersion\Uninstall\{8F9B3C21-7A4D-4E81-B123-RINPDF50}_is1', 'UninstallString', UninstExe) then
  begin
    UninstExe := RemoveQuotes(UninstExe);
    if FileExists(UninstExe) and (CompareText(ExtractFileDir(UninstExe), ExpandConstant('{app}')) <> 0) then
      Exec(UninstExe, '/VERYSILENT /NORESTART /SUPPRESSMSGBOXES', '', SW_HIDE, ewWaitUntilTerminated, ResCode);
  end;
end;

procedure RefreshWindowsShellIconCache();
var
  ResCode: Integer;
begin
  // Làm mới ngay bộ nhớ đệm Icon của Windows Explorer, Taskbar & Khay hệ thống để hiện Logo RP 3D mới tức thì!
  if FileExists(ExpandConstant('{sys}\ie4uinit.exe')) then
  begin
    Exec(ExpandConstant('{sys}\ie4uinit.exe'), '-ClearIconCache', '', SW_HIDE, ewWaitUntilTerminated, ResCode);
    Exec(ExpandConstant('{sys}\ie4uinit.exe'), '-show', '', SW_HIDE, ewWaitUntilTerminated, ResCode);
  end;
end;

// Microsoft Edge WebView2 Runtime: bắt buộc để hiển thị giao diện. Máy mới / Windows 10 cũ có thể chưa có
// -> tự phát hiện, tải bộ cài chính thức của Microsoft và cài im lặng. (VC++ runtime đã được đóng gói sẵn trong _internal.)
const
  WebView2ClientKey = 'Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}';
  WebView2SetupUrl = 'https://go.microsoft.com/fwlink/p/?LinkId=2124703';

var
  RuntimeDownloadPage: TDownloadWizardPage;

function HasWebView2Version(RootKey: Integer; SubKey: String): Boolean;
var
  Ver: String;
begin
  Result := RegQueryStringValue(RootKey, SubKey, 'pv', Ver) and (Ver <> '') and (Ver <> '0.0.0.0');
end;

function IsWebView2RuntimeInstalled(): Boolean;
begin
  Result := HasWebView2Version(HKLM32, 'SOFTWARE\' + WebView2ClientKey);
  if (not Result) and IsWin64 then
    Result := HasWebView2Version(HKLM64, 'SOFTWARE\' + WebView2ClientKey);
  if not Result then
    Result := HasWebView2Version(HKCU, 'Software\' + WebView2ClientKey);
end;

procedure InitializeWizard();
begin
  RuntimeDownloadPage := CreateDownloadPage('Đang chuẩn bị thành phần hệ thống', 'Tự động tải và cài Microsoft Edge WebView2 Runtime còn thiếu trên máy...', nil);
end;

function NextButtonClick(CurPageID: Integer): Boolean;
var
  ResCode: Integer;
begin
  Result := True;
  if (CurPageID = wpReady) and (not IsWebView2RuntimeInstalled()) then
  begin
    RuntimeDownloadPage.Clear;
    RuntimeDownloadPage.Add(WebView2SetupUrl, 'MicrosoftEdgeWebview2Setup.exe', '');
    RuntimeDownloadPage.Show;
    try
      try
        RuntimeDownloadPage.Download;
        Exec(ExpandConstant('{tmp}\MicrosoftEdgeWebview2Setup.exe'), '/silent /install', '', SW_HIDE, ewWaitUntilTerminated, ResCode);
      except
        SuppressibleMsgBox('Không tải được Microsoft Edge WebView2 Runtime: ' + GetExceptionMessage + #13#10 +
          'Vui lòng kết nối Internet hoặc cài thủ công tại ' + WebView2SetupUrl, mbError, MB_OK, IDOK);
      end;
    finally
      RuntimeDownloadPage.Hide;
    end;
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssInstall then
  begin
    RemoveLegacyInstallAndDuplicates();
  end
  else if CurStep = ssPostInstall then
  begin
    RefreshWindowsShellIconCache();
  end;
end;
