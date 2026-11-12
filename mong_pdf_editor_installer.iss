; ============================================================
; Mong PDF Editor - Inno Setup 스크립트
;
; 사용법 (README_Setup_파일생성.txt 참고):
;   1. 이 .iss 파일을 `dist` 폴더와 같은 경로(프로젝트 루트)에 둔다.
;      프로젝트 루트에는 다음이 함께 있어야 한다:
;        - dist\Mong PDF Editor\   (PyInstaller --onedir 빌드 결과물)
;        - icon.ico                (설치 프로그램 자체의 아이콘으로 재사용)
;   2. Inno Setup Compiler로 이 파일을 열고 Compile (Ctrl+F9)
;   3. installer_output\MongPDFEditor_Setup.exe 생성됨
; ============================================================

#define MyAppName "Mong PDF Editor"
#define MyAppVersion "1.51"
#define MyAppPublisher "Mong PDF Editor"
#define MyAppExeName "Mong PDF Editor.exe"
#define MyBuildDir "dist\Mong PDF Editor"
; 한글 보안모듈 DLL(한글 변환 시 '파일 접근 허용' 경고창 방지) — 이 파일 이름이 다르면 아래 한 줄만 고칠 것
#define MyHwpDll "FilePathCheckerModuleExample.dll"

[Setup]
; 이 GUID는 이 앱 전용 — 다른 프로젝트에 재사용하지 말 것 (업데이트 설치 인식에 쓰임)
AppId={{3157386B-9957-4DB9-AE25-71EDE48C044B}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
UninstallDisplayIcon={app}\{#MyAppExeName}
OutputDir=installer_output
OutputBaseFilename=MongPDFEditor_Setup
SetupIconFile=icon.ico
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
; 관리자 권한 없이도 사용자 폴더에 설치 가능하게 하려면 아래를 lowest로 바꿔도 됨
PrivilegesRequired=admin
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
; PyInstaller --onedir 결과물(logo.png, app_icon.png 포함) 통째로 복사
Source: "{#MyBuildDir}\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs ignoreversion
; 한글 보안모듈 DLL: 프로젝트 루트(이 .iss 옆)에 두면 프로그램 폴더로 복사됨. 없으면 건너뜀(경고창만 계속 뜸)
Source: "{#MyHwpDll}"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent

[Registry]
; ---- PDF "연결 프로그램" 목록(Open With)에 등록 ----
Root: HKLM; Subkey: "SOFTWARE\Classes\Applications\{#MyAppExeName}\shell\open\command"; \
    ValueType: string; ValueName: ""; ValueData: """{app}\{#MyAppExeName}"" ""%1"""; Flags: uninsdeletekey
Root: HKLM; Subkey: "SOFTWARE\Classes\Applications\{#MyAppExeName}\SupportedTypes"; \
    ValueType: string; ValueName: ".pdf"; ValueData: ""; Flags: uninsdeletekey
Root: HKLM; Subkey: "SOFTWARE\Classes\Applications\{#MyAppExeName}"; \
    ValueType: string; ValueName: "FriendlyAppName"; ValueData: "{#MyAppName}"; Flags: uninsdeletekey

; ---- 프로그램이 실행 중 QSettings로 저장하는 사용자 설정 레지스트리를 ----
; ---- 제거할 때 함께 깨끗이 지움 (HKCU\Software\MongPDFEditor) ----
Root: HKCU; Subkey: "Software\MongPDFEditor"; Flags: uninsdeletekey

; ---- 한글 보안모듈 등록 (HKCU) — 프로그램 폴더로 복사된 DLL을 가리킴 ----
; 앱도 한글 변환을 시작할 때 실제 사용자 계정 기준으로 같은 값을 다시 확인/등록한다
Root: HKCU; Subkey: "SOFTWARE\HNC\HwpAutomation\Modules"; ValueType: string; \
    ValueName: "FilePathCheckerModule"; ValueData: "{app}\{#MyHwpDll}"; \
    Flags: uninsdeletevalue; Check: FileExists(ExpandConstant('{app}\{#MyHwpDll}'))

[UninstallDelete]
; 실행 중 생성됐을 수 있는 캐시/임시 파일이 있다면 여기에 추가 (현재는 해당 없음)
