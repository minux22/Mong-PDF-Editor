[빌드 유의사항]

1. 소스코드 = MongPDFEditor.py

2. logo.png, app_icon.png, icon.ico 파일이 위 소스코드 파일과 같은 경로(폴더)에 있어야 함
   - logo.png     : 시작 시 뜨는 스플래시 카드용 (없으면 도형으로 그린 로고로 자동 대체됨)
   - app_icon.png : 작업표시줄/제목표시줄 아이콘 (정사각형, 없으면 아이콘 미설정)
   - icon.ico     : 빌드된 exe 자체의 아이콘 (탐색기·작업표시줄에 표시, 16~256px 포함)

3. 해당 위치(폴더)에서 우클릭, [터미널에서 열기]

4. 빌드
python -m PyInstaller --onedir --windowed --noupx --add-data "logo.png;." --add-data "app_icon.png;." --icon "icon.ico" --name "Mong PDF Editor" MongPDFEditor.py

5. dist\Mong PDF Editor\ 폴더에 실행파일(exe) 생성
