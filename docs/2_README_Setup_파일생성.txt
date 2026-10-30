배포/설치용 Setup 파일생성

1. Inno Setup 설치 (무료): https://jrsoftware.org/isdl.php
2. 빌드 → `dist\Mong PDF Editor\` 폴더 생성
3. mong_pdf_editor_installer.iss 파일을 `dist` 폴더와 같은 경로(폴더)에 두기
4. Inno Setup Compiler로 위 `.iss` 파일 열고 Compile (Ctrl+F9)
5. installer_output 폴더에 MongPDFEditor_Setup.exe 생성


※ 인스톨러 역할
- C:\Program Files\Mong PDF Editor\에 정식 설치 (logo.png, app_icon.png도 같이 들어감)
- 시작 메뉴 + 선택적 바탕화면 바로가기
- 제어판 → 프로그램 추가/제거에 정상 등록되어 표준 방식으로 삭제 가능
- PDF "연결 프로그램" 목록에도 자동 등록
- 제거 시 레지스트리(HKCU\Software\MongPDFEditor)까지 깨끗이 같이 삭제


[추가] 한글 변환 경고창('파일 접근 허용') 없애기
 - 한글 보안모듈 DLL(FilePathCheckerModuleExample.dll)을 프로젝트 루트(.iss 파일 옆)에 둔다.
   DLL 파일 이름이 다르면 .iss 맨 위의 #define MyHwpDll 값만 바꾼다.
 - 설치하면 DLL이 프로그램 폴더로 복사되고 레지스트리(HKCU\SOFTWARE\HNC\HwpAutomation\Modules)에 등록된다.
 - 앱도 한글 변환을 시작할 때 같은 값을 현재 사용자 계정에 다시 등록하므로 별도 조작은 필요 없다.
 - DLL이 없으면 건너뛰며, 이 경우 변환은 되지만 경고창은 계속 뜬다.
