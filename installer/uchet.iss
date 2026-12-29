; Учёт механика — установщик Inno Setup 7.
; Сборка: ISCC.exe uchet.iss
; Тестовая сборка: ISCC.exe /DTEST_BUILD=1 uchet.iss
; Тестовая с заменой базы: /DTEST_BUILD=1 /DREPLACE_DATA=1

#define AppName "Учёт механика"
#define AppVersion "1.11"
#define SourceRoot ".."
#define Launcher "UchetMechanika.bat"
#define LauncherExe "runtime\pythonw.exe"
#define LauncherArgs "main.py"
#define AppIcon "uchet.ico"

#ifndef TEST_BUILD
  #define TEST_BUILD 0
#endif

#ifndef PERSONAL_BUILD
  #define PERSONAL_BUILD 0
#endif

#ifndef CLEAN_BUILD
  #define CLEAN_BUILD 0
#endif

#ifndef WIN7_BUILD
  #define WIN7_BUILD 0
#endif

#ifndef REPLACE_DATA
  #define REPLACE_DATA 0
#endif

#if PERSONAL_BUILD
  #define BuildTitle "Учёт механика — моя"
  #define InstallDirName "UchetATGSM-Personal"
  #define ShortcutName "Учёт механика (моя)"
  #define OutputName "UchetMehanika-Personal-" + AppVersion
  #define BuildAppId "{{C4E8B2A1-6D3F-4B7C-9A5E-1F2D3C4B5A60}}"
  #define DataRoot "..\build\data-personal"
#elif TEST_BUILD
  #define BuildTitle "Учёт механика — тестовая сборка"
  #define InstallDirName "UchetATGSM-Test"
  #define ShortcutName "Учёт механика (тест)"
  #define OutputName "UchetMehanika-Test-" + AppVersion
  #define BuildAppId "{{3F8A7BCC-836A-4A31-BCEB-59F06C0D676C}"
  #define DataRoot "..\data"
#else
  #define BuildTitle "Учёт механика"
  #define InstallDirName "UchetATGSM"
  #define ShortcutName "Учёт механика"
  #define OutputName "UchetMehanika-Clean-" + AppVersion
  #define BuildAppId "{{8FA0C6C3-9A58-4542-B430-9FBD420DF2C5}"
  #define DataRoot "..\build\data-clean"
#endif

#if PERSONAL_BUILD
  #define DataFlags "ignoreversion recursesubdirs createallsubdirs onlyifdoesntexist uninsneveruninstall"
#elif TEST_BUILD
  #if REPLACE_DATA
    #define DataFlags "ignoreversion recursesubdirs createallsubdirs uninsneveruninstall"
  #else
    #define DataFlags "ignoreversion recursesubdirs createallsubdirs onlyifdoesntexist uninsneveruninstall"
  #endif
#else
  #define DataFlags "ignoreversion recursesubdirs createallsubdirs onlyifdoesntexist uninsneveruninstall"
#endif

[Setup]
AppId={#BuildAppId}
AppName={#BuildTitle}
AppVersion={#AppVersion}
AppVerName={#BuildTitle} {#AppVersion}
AppPublisher=Учёт механика
DefaultDirName={localappdata}\{#InstallDirName}
DefaultGroupName={#BuildTitle}
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=..\dist
#if WIN7_BUILD
OutputBaseFilename={#OutputName}-Win7
#else
OutputBaseFilename={#OutputName}
#endif
Compression=lzma2/max
SolidCompression=yes
SetupIconFile={#AppIcon}
UninstallDisplayIcon={app}\uchet.ico
UninstallDisplayName={#BuildTitle} {#AppVersion}
#if WIN7_BUILD
ArchitecturesAllowed=x64
ArchitecturesInstallIn64BitMode=x64
WizardStyle=classic
#else
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
WizardStyle=modern
#endif
MinVersion=6.1sp1
CloseApplications=yes
RestartApplications=no
SetupLogging=yes
VersionInfoVersion={#AppVersion}.0
VersionInfoProductName={#BuildTitle}
VersionInfoProductTextVersion={#AppVersion}
VersionInfoDescription={#BuildTitle}

[Languages]
Name: "russian"; MessagesFile: "compiler:Languages\Russian.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

#if TEST_BUILD
  #if REPLACE_DATA
[InstallDelete]
Type: files; Name: "{app}\data\uchet.db"
Type: files; Name: "{app}\data\uchet.db-wal"
Type: files; Name: "{app}\data\uchet.db-shm"
Type: files; Name: "{app}\data\uchet.db-journal"
  #endif
#endif

[Files]
Source: "{#SourceRoot}\main.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#SourceRoot}\install_deps.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#SourceRoot}\migrate.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#SourceRoot}\{#Launcher}"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#SourceRoot}\requirements.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#SourceRoot}\version.json"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#SourceRoot}\LICENSE"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#SourceRoot}\README.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#AppIcon}"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#SourceRoot}\core\*"; DestDir: "{app}\core"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#SourceRoot}\ui\*"; DestDir: "{app}\ui"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#SourceRoot}\sources\*"; DestDir: "{app}\sources"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#SourceRoot}\templates\*"; DestDir: "{app}\templates"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#SourceRoot}\agent\*"; DestDir: "{app}\agent"; Excludes: "config.json,*.log,__pycache__"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#SourceRoot}\runtime\*"; DestDir: "{app}\runtime"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#SourceRoot}\vendor\*"; DestDir: "{app}\vendor"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#DataRoot}\*"; DestDir: "{app}\data"; Excludes: "*.db-wal,*.db-shm,*.tmp,*.log"; Flags: {#DataFlags}

[Icons]
Name: "{group}\{#ShortcutName}"; Filename: "{app}\{#LauncherExe}"; Parameters: "{#LauncherArgs}"; WorkingDir: "{app}"; IconFilename: "{app}\uchet.ico"
Name: "{group}\Папка с данными"; Filename: "{app}\data"
Name: "{group}\Удалить программу"; Filename: "{uninstallexe}"
Name: "{group}\Удалённый агент VK"; Filename: "{app}\agent\start_vk_agent.bat"; WorkingDir: "{app}"; IconFilename: "{app}\uchet.ico"
Name: "{autodesktop}\{#ShortcutName}"; Filename: "{app}\{#LauncherExe}"; Parameters: "{#LauncherArgs}"; WorkingDir: "{app}"; IconFilename: "{app}\uchet.ico"; Tasks: desktopicon

[Dirs]
Name: "{app}\data"; Flags: uninsneveruninstall
Name: "{app}\data\gsm_report"; Flags: uninsneveruninstall
Name: "{app}\backup"; Flags: uninsneveruninstall
Name: "{app}\backup\auto"; Flags: uninsneveruninstall
Name: "{app}\backup\daily"; Flags: uninsneveruninstall
Name: "{app}\results"; Flags: uninsneveruninstall

[Run]
Filename: "{app}\{#LauncherExe}"; Parameters: "{#LauncherArgs}"; Description: "Запустить {#BuildTitle}"; WorkingDir: "{app}"; Flags: nowait postinstall skipifsilent

[Code]
#if WIN7_BUILD
function InitializeSetup(): Boolean;
var
  NeedUcrt: Boolean;
begin
  Result := True;
  NeedUcrt := (GetWindowsVersion >= $00060100) and
    (GetWindowsVersion < $00060200) and
    (not FileExists(ExpandConstant('{sys}\api-ms-win-crt-runtime-l1-1-0.dll')));
  if NeedUcrt then
    if MsgBox(
      'На Windows 7 не найден компонент Universal CRT.' + #13#10 +
      'Без него программа не запустится.' + #13#10#13#10 +
      'Установите обновление Windows KB2999226 или Visual C++ ' +
      '2015-2019 (x64), затем продолжите установку.' + #13#10#13#10 +
      'Продолжить установку сейчас?',
      mbConfirmation, MB_YESNO
    ) = IDNO then
      Result := False;
end;
#endif
