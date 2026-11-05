[빌드 유의사항]

1. 소스코드 = MongPDFEditor.py

2. logo.png, app_icon.png, icon.ico 파일이 위 소스코드 파일과 같은 경로(폴더)에 있어야 함
   - logo.png     : 시작 시 뜨는 스플래시 카드용 (없으면 도형으로 그린 로고로 자동 대체됨)
   - app_icon.png : 작업표시줄/제목표시줄 아이콘 (정사각형, 없으면 아이콘 미설정)
   - icon.ico     : 빌드된 exe 자체의 아이콘 (탐색기·작업표시줄에 표시, 16~256px 포함)
   - animals 폴더 : 저장소의 assets\animals 폴더를 소스코드 옆에 'animals'라는 이름으로 복사
                    (메뉴 > 테마에서 고르는 동물 캐릭터. <동물>_logo.png = 스플래시, <동물>_body.png = 아이콘·정보창·빈 화면)
                    없으면 위의 logo.png / app_icon.png로 대체됨

3. 해당 위치(폴더)에서 우클릭, [터미널에서 열기]

4. 빌드
python -m PyInstaller --onedir --windowed --noupx --add-data "logo.png;." --add-data "app_icon.png;." --add-data "animals;animals" --icon "icon.ico" --name "Mong PDF Editor" MongPDFEditor.py

5. dist\Mong PDF Editor\ 폴더에 실행파일(exe) 생성

6. (선택) 한글 변환 경고창 제거용 보안모듈 DLL
   - 한컴 개발자센터(https://developer.hancom.com/hwpautomation)의 '보안모듈(Automation).zip'에서 DLL(FilePathCheckerModuleExample.dll, 한컴 배포 파일, 저장소에 미포함)을 받아 소스코드와 같은 폴더에 둔다.
   - 없어도 빌드는 되지만 HWP 변환 때 '파일 접근 허용' 경고창이 계속 뜬다. (자세한 내용: README.md, 2번 문서)
