# Mong PDF Editor

PDF를 빠르게 열어 보고, 페이지 단위로 편집·인쇄하는 가벼운 데스크톱 프로그램입니다. (Python · PyQt5 · PyMuPDF)

- 단일 / 두 쪽 / 와이드 보기, 페이지뷰(썸네일) 연동, 키보드만으로 선택 페이지 인쇄
- 페이지 복사·잘라내기·붙여넣기·삭제·순서 변경, 병합, 이미지 내보내기
- 가리기·글자 지우기·글자 바꾸기 (글자 선택 후 오른쪽 클릭, 또는 점선 네모로 영역 지정 — 덮는 게 아니라 실제로 지움)
- 쪽 번호를 파일에 넣기 (인쇄용 덧씌우기와 별개로 문서에 실제로 기록)
- PDF 용량 줄이기 — 그림 재압축·글꼴 줄이기·군더더기 정리 (원본은 그대로 두고 새 파일로)
- 그림(JPG/PNG/BMP/GIF/TIFF/WEBP) → PDF 변환 — 끌어다 놓으면 A4 한 장씩으로 바뀌어 들어감
- HWP/HWPX → PDF 변환 (Windows + 한컴오피스 한글 필요)

변경 내용은 [CHANGELOG.md](CHANGELOG.md), 빌드·설치 방법은 [docs](docs) 폴더를 참고하세요.

라이선스: **GNU AGPL v3.0** ([LICENSE](LICENSE)) — PDF 처리에 쓰는 PyMuPDF가 AGPL이라 이 프로그램도 같은 라이선스를 따릅니다. 함께 배포되는 구성 요소 고지는 [NOTICE.md](NOTICE.md)를 참고하세요.

## 직접 빌드하려면 (Windows)

0. `pip install -r requirements.txt`로 빌드 환경을 맞춥니다. (PC마다 패키지 버전이 다르면 같은 소스라도 동작이 달라질 수 있습니다.)
1. [docs/1_README_빌드.txt](docs/1_README_빌드.txt)대로 PyInstaller로 exe를 만듭니다.
2. [docs/2_README_Setup_파일생성.txt](docs/2_README_Setup_파일생성.txt)대로 Inno Setup으로 설치 파일을 만듭니다.

### ⚠ 한글 보안모듈 DLL은 저장소에 없습니다 (직접 구해서 같이 두세요)

HWP 변환 때 한글이 "파일 접근을 허용하시겠습니까?" 경고창을 띄우는데, 이를 없애려면 한컴이 배포하는 **보안모듈 DLL**이 필요합니다. 한컴 소유 파일이라 이 저장소에는 포함하지 않았습니다. (개인의 비상업적 이용은 자유, 상업적 이용은 한컴 승인·별도 라이선스가 필요하다고 한컴 페이지에 안내돼 있습니다.)

1. [한컴 개발자센터 한글 오토메이션](https://developer.hancom.com/hwpautomation) 페이지에서 **보안모듈(Automation).zip**을 받아 압축을 풉니다.
   (직접 링크: [보안모듈(Automation).zip](https://github.com/hancom-io/devcenter-archive/raw/main/hwp-automation/%EB%B3%B4%EC%95%88%EB%AA%A8%EB%93%88%28Automation%29.zip))
2. DLL을 `MongPDFEditor.py`, `mong_pdf_editor_installer.iss`와 **같은 폴더**에 둡니다.
   - 파일 이름은 `FilePathCheckerModuleExample.dll`입니다. 다르면 `.iss` 맨 위의 `#define MyHwpDll` 값을 실제 이름으로 바꿉니다.
3. 평소처럼 빌드·설치하면 DLL이 프로그램 폴더로 복사되고 레지스트리에 자동 등록됩니다.

DLL이 없어도 빌드와 설치, HWP 변환은 모두 되지만 **경고창이 계속 뜹니다.**
