[빌드 유의사항]

0. 사전 설치 (빌드용 PC에서 최초 1회)
   ① Python 3 설치 (python.org)
      - 설치 첫 화면에서 "Add python.exe to PATH" 체크
   ② 터미널(cmd 또는 PowerShell)에서 라이브러리 설치
      pip install pymupdf PyQt5 pyinstaller pywin32
      - pymupdf, PyQt5 : 프로그램 실행에 필요
      - pyinstaller    : exe 빌드에 필요
      - pywin32        : HWP-PDF 변환 기능용 (빌드 PC에만 설치하면 되고, 사용자 PC에는 불필요)
   ③ (선택) 설치 파일(Setup.exe)까지 만들 경우 Inno Setup 설치
      - https://jrsoftware.org/isdl.php
   ④ (선택) HWP 변환까지 직접 테스트하려면 한컴오피스 한글이 설치된 PC여야 함

1. 소스코드 = MongPDFEditor.py

2. 빌드 폴더를 아래처럼 준비 (폴더 이름·위치는 자유, 예: C:\MongBuild)

   C:\MongBuild\
   ├─ MongPDFEditor.py
   ├─ mong_pdf_editor_installer.iss        ← Setup.exe 만들 때 사용 (2번 문서)
   ├─ logo.png                             ← 예비 스플래시 그림
   ├─ app_icon.png                         ← 예비 창 아이콘
   ├─ icon.ico                             ← exe 파일 자체의 아이콘 (탐색기·바로가기에 표시, 16~256px 포함)
   ├─ FilePathCheckerModuleExample.dll     ← (선택) 한글 변환 경고창 제거용, 아래 6번
   └─ animals\                             ← 저장소의 assets\animals 폴더를 통째로 복사
       ├─ pomeranian_logo.png          스플래시 (MONG PDF EDITOR 글자 있는 그림)
       ├─ pomeranian_logo_closed.png   스플래시에서 깜빡일 때 (눈 감은 그림)
       ├─ pomeranian_body.png          창 아이콘·프로그램 정보·빈 화면 (글자 없는 그림)
       ├─ pomeranian_body_closed.png   빈 화면·프로그램 정보에서 깜빡일 때
       ├─ pomeranian_paw.png           변환·인쇄·저장 진행창의 발자국
       └─ … (동물마다 같은 5장, 모두 50장)

   - logo.png, app_icon.png, icon.ico 는 저장소 assets 폴더에 있는 것을 쓰면 됨
   - 스플래시·창 아이콘은 평소엔 메뉴 > 테마... 의 Friends에서 고른 동물 그림을 쓰고,
     animals 폴더 그림을 못 찾을 때만 logo.png / app_icon.png 로 대신함
     (둘 다 없으면 스플래시는 도형으로 그린 로고, 아이콘은 미설정)
   - 그림 파일 이름은 바꾸지 말 것 (프로그램이 이름으로 찾음)
   - 설정창에 안 보이는 동물(슈나우저·프렌치 불독·삼색 고양이·러시안 블루) 그림도 같이 들어 있어도 됨

3. 해당 위치(폴더)에서 우클릭, [터미널에서 열기]

4. 빌드 (한 줄로 입력)
python -m PyInstaller --onedir --windowed --noupx --add-data "logo.png;." --add-data "app_icon.png;." --add-data "animals;animals" --icon "icon.ico" --hidden-import win32com.client --hidden-import pythoncom --name "Mong PDF Editor" MongPDFEditor.py

   - logo.png 나 app_icon.png 가 없으면 빌드가 멈추므로, 그때는 해당 --add-data 부분만 지우고 빌드

5. dist\Mong PDF Editor\ 폴더에 실행파일(exe) 생성
   - 그림은 dist\Mong PDF Editor\_internal\animals\ 에 들어감 (PyInstaller 6 기준). 이 폴더가 있으면 정상
   - 확인: exe 실행 → 동물이 통 튀어 오르는 스플래시가 나오면 그림이 제대로 들어간 것

6. (선택) 한글 변환 경고창('파일 접근 허용') 제거용 보안모듈 DLL
   - 한컴 개발자센터(https://developer.hancom.com/hwpautomation)의 '보안모듈(Automation).zip'에서
     FilePathCheckerModuleExample.dll (한컴 배포 파일, 저장소에 미포함)을 받아 소스코드와 같은 폴더에 둔다.
   - DLL은 빌드 명령에 넣지 않아도 됨 → Setup.exe를 만들 때 설치 스크립트가 프로그램 폴더로 복사·등록함 (2번 문서)
   - 없어도 빌드와 HWP 변환은 되지만, 변환할 때 경고창이 계속 뜬다.
