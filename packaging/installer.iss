; =============================================================================
; Inno Setup 6 Installer — BHPP Report Auto v2.0 (VNPD)
;   - Chuẩn chống nhận nhầm virus (Kaspersky PDM / Windows Defender)
;   - Không spawn PowerShell ẩn, không taskkill /F (dùng CloseApplications=yes)
;   - Autostart mặc định TẮT (Flags: unchecked, opt-in)
;   - Dữ liệu runtime cô lập tại %LOCALAPPDATA%\BHPPReportAuto
; =============================================================================

#ifndef MyAppVersion
  #define MyAppVersion "2.0.0"
#endif

#define MyAppName "BHPP Report Auto"
#define MyAppPublisher "VNPD - Nha May Thuy Dien Bac Binh"
#define MyAppURL "https://vnpd.vn"
#define MyAppExeName "BHPPReportAuto.exe"

[Setup]
AppId={{A7C4E912-3D6B-4F88-9B51-2E8A0C7D41F9}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} v{#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
AppSupportURL={#MyAppURL}
DefaultDirName=C:\BHPPReportAuto
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=..\dist_installer
OutputBaseFilename=BHPPReportAuto_Setup_v{#MyAppVersion}
SetupIconFile=..\app_icon.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes
CloseApplicationsFilter=*.exe,*.dll,*.pyd
RestartApplications=no
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
VersionInfoVersion={#MyAppVersion}.0
VersionInfoCompany={#MyAppPublisher}
VersionInfoDescription=Trinh cai dat {#MyAppName} (VNPD)
VersionInfoProductName={#MyAppName}
VersionInfoProductVersion={#MyAppVersion}.0

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Tạo biểu tượng (Shortcut) ngoài màn hình Desktop"; GroupDescription: "Tùy chọn lối tắt:"
Name: "autostart"; Description: "Tự động khởi động cùng Windows"; GroupDescription: "Tùy chọn hệ thống:"; Flags: unchecked

[Files]
Source: "..\dist\BHPPReportAuto\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs; Excludes: "*.pfx,*.p12,*.key,*.pwd,*.tmp,.env,service_account.json,credentials.json,bot_email_pxvh.json,config.json,token.json"
Source: "..\certs\ThuyDienDaiNinh_CodeSigning.cer"; DestDir: "{app}\certs"; Flags: ignoreversion
Source: "..\certs\Install_Internal_Cert.bat"; DestDir: "{app}\certs"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{app}\{#MyAppExeName}"
Name: "{group}\Cài chứng chỉ tin cậy nội bộ"; Filename: "{app}\certs\Install_Internal_Cert.bat"; WorkingDir: "{app}\certs"
Name: "{group}\Gỡ cài đặt {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{userdesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Registry]
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueType: string; ValueName: "BHPPReportAuto"; ValueData: """{app}\{#MyAppExeName}"" --minimized"; Flags: uninsdeletevalue; Tasks: autostart

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Mở {#MyAppName} ngay sau khi cài đặt"; Flags: nowait postinstall skipifsilent

[Code]
procedure CurStepChanged(CurStep: TSetupStep);
var
  DataDir: String;
begin
  if CurStep = ssPostInstall then
  begin
    DataDir := ExpandConstant('{localappdata}\BHPPReportAuto');
    ForceDirectories(DataDir);
  end;
end;
