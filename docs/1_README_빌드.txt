exe 빌드

1. 사전 설치 (빌드 PC에서 최초 1회)
   - Python 3 설치: https://www.python.org (설치 첫 화면에서 "Add python.exe to PATH" 체크)
   - 라이브러리 설치: 터미널에서 아래 명령 실행
     pip install pymupdf PyQt5 pyinstaller pywin32
2. 빌드 폴더 준비 (폴더 이름·위치는 자유)

   C:\MongBuild\
   ├─ MongPDFEditor.py
   ├─ logo.png
   ├─ app_icon.png
   ├─ icon.ico
   └─ animals\        ← 저장소의 assets\animals 폴더를 통째로 복사

3. 빌드 폴더에서 우클릭 → [터미널에서 열기]
4. 아래 명령을 한 줄로 입력해 빌드

python -m PyInstaller --onedir --windowed --noupx --add-data "logo.png;." --add-data "app_icon.png;." --add-data "animals;animals" --icon "icon.ico" --hidden-import win32com.client --hidden-import pythoncom --name "Mong PDF Editor" MongPDFEditor.py

5. dist\Mong PDF Editor\ 폴더에 Mong PDF Editor.exe 생성
6. exe 실행 → 동물이 통 튀어 오르는 스플래시가 나오면 정상


※ 파일 설명
- MongPDFEditor.py : 소스코드
- logo.png         : 예비 스플래시 그림 (동물 그림을 못 찾을 때만 사용)
- app_icon.png     : 예비 창 아이콘 (동물 그림을 못 찾을 때만 사용)
- icon.ico         : exe 파일 자체의 아이콘 (탐색기·바로가기에 표시)
- animals\         : 메뉴 > 테마...의 Friends 동물 그림 (동물마다 5장, 모두 50장)
    <동물>_logo.png / _logo_closed.png : 스플래시 (글자 있는 그림 / 눈 감은 그림 — 1.38부터 눈 감은 그림은 쓰지 않음)
    <동물>_body.png / _body_closed.png : 창 아이콘·프로그램 정보·빈 화면 (글자 없는 그림 / 눈 감은 그림)
    <동물>_paw.png                     : 진행창 발자국
    <동물>_sniff_01.png ~ 순서대로      : 코 킁킁 동작 프레임 (있는 동물만, 현재 포메라니안 14장)


※ 참고
- 그림 파일 이름은 변경 금지 (프로그램이 이름으로 찾음)
- logo.png·app_icon.png·icon.ico는 저장소 assets 폴더의 파일 사용
- logo.png·app_icon.png가 없으면 빌드 명령에서 해당 --add-data 부분 삭제 후 빌드
- 동물 그림은 dist\Mong PDF Editor\_internal\animals\ 에 포함됨 (PyInstaller 6 기준)
- pywin32는 HWP-PDF 변환용으로, 빌드 PC에만 설치하면 됨 (사용자 PC에는 불필요)
- HWP 변환을 직접 테스트하려면 한컴오피스 한글이 설치된 PC 필요
- Setup.exe 만들기는 [2_README_Setup_파일생성] 참고


[추가] 한글 변환 경고창('파일 접근 허용') 없애기
 - 한컴 개발자센터(https://developer.hancom.com/hwpautomation)의 '보안모듈(Automation).zip'에서
   FilePathCheckerModuleExample.dll을 받아 빌드 폴더에 둔다. (한컴 배포 파일, 저장소에 미포함)
 - 빌드 명령에는 넣지 않는다. Setup.exe를 만들 때 설치 스크립트가 프로그램 폴더로 복사하고 등록한다.
 - DLL이 없어도 빌드와 변환은 되지만, 변환할 때 경고창이 계속 뜬다.
