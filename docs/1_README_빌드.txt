[빌드 유의사항]

1. 소스코드 = MongPDFEditor.py

2. 빌드 폴더를 아래처럼 준비 (예: C:\MongBuild — 경로 이름은 자유)

   C:\MongBuild\
   ├─ MongPDFEditor.py
   ├─ logo.png                    ← 스플래시 예비 그림 (동물 그림이 없을 때만 쓰임)
   ├─ app_icon.png                ← 창 아이콘 예비 그림 (동물 그림이 없을 때만 쓰임)
   ├─ icon.ico                    ← exe 파일 자체의 아이콘 (탐색기·바로가기에 보이는 것, 16~256px 포함)
   ├─ FilePathCheckerModuleExample.dll   ← (선택) 한글 변환 경고창 제거용, 아래 6번
   └─ animals\                    ← 저장소의 assets\animals 폴더를 통째로 복사해 이름만 animals 로
       ├─ pomeranian_logo.png         스플래시 (MONG PDF EDITOR 글자 있는 그림)
       ├─ pomeranian_logo_closed.png  스플래시에서 깜빡일 때 (눈 감은 그림)
       ├─ pomeranian_body.png         창 아이콘·프로그램 정보·빈 화면 (글자 없는 그림)
       ├─ pomeranian_body_closed.png  빈 화면·프로그램 정보에서 깜빡일 때
       ├─ pomeranian_paw.png          변환·인쇄·저장 진행창의 발자국
       └─ … (동물마다 같은 5장, 모두 50장)

   - 파일 이름은 바꾸지 말 것 (프로그램이 이름으로 찾음)
   - 설정창에 안 보이는 동물(슈나우저·프렌치 불독·삼색 고양이·러시안 블루) 그림도 같이 들어 있어도 됨
   - logo.png 나 app_icon.png 가 없다면, 아래 빌드 명령에서 그 파일의 --add-data 부분만 지우면 됨

3. 해당 위치(폴더)에서 우클릭, [터미널에서 열기]

4. 빌드 (한 줄로 입력)
python -m PyInstaller --onedir --windowed --noupx --add-data "logo.png;." --add-data "app_icon.png;." --add-data "animals;animals" --icon "icon.ico" --name "Mong PDF Editor" MongPDFEditor.py

5. dist\Mong PDF Editor\ 폴더에 실행파일(exe) 생성
   - 그림은 dist\Mong PDF Editor\_internal\animals\ 에 들어감 (PyInstaller 6 기준). 이 폴더가 있으면 정상
   - 확인: exe 실행 → 동물이 통 튀어 오르는 스플래시가 나오면 그림이 제대로 들어간 것

6. (선택) 한글 변환 경고창 제거용 보안모듈 DLL
   - 한컴 개발자센터(https://developer.hancom.com/hwpautomation)의 '보안모듈(Automation).zip'에서 DLL(FilePathCheckerModuleExample.dll, 한컴 배포 파일, 저장소에 미포함)을 받아 소스코드와 같은 폴더에 둔다.
   - 없어도 빌드는 되지만 HWP 변환 때 '파일 접근 허용' 경고창이 계속 뜬다. (자세한 내용: README.md, 2번 문서)

7. 설치파일(Setup.exe) 만들기는 2번 문서 참고 — dist\Mong PDF Editor\ 안의 하위 폴더(animals 포함)는 설치 스크립트가 통째로 복사하므로 따로 할 일 없음
