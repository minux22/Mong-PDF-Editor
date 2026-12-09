"""
Mong PDF Editor  (버전 1.01)
- PDF를 열면 현재 쪽이 창 크기에 맞춰(페이지 맞춤) 표시됨 — 이 상태가 줌아웃 최대치
- Ctrl + 마우스 휠로 줌인/줌아웃 (올리면 확대, 내리면 축소, 페이지 맞춤 아래로는 더 축소 안 됨)
- 확대된 상태: 클릭 후 드래그하면 페이지 안을 이동(패닝, 커서가 움켜쥔 손 모양으로 바뀜),
  일반 휠은 페이지 안에서 위아래로 스크롤
- 페이지 맞춤(줌아웃 최대) 상태: 일반 휠을 굴리면 이전/다음 쪽으로 넘어감
- 상단 "쪽 번호" 입력칸에 숫자를 입력하고 그 칸에서 Enter를 누르면 해당 쪽으로 이동 (인쇄되지 않으며, 이동 후 칸은 다시 비워짐)
- 입력칸 밖에서 Enter를 누르면 현재 화면에 보이는 쪽이 확인창 없이 바로 인쇄됨
- Ctrl+P를 누르면 상세 인쇄 대화상자가 뜸 (프린터 선택, 모두/현재/범위 지정, 가로·세로,
  한 면에 2쪽씩, 양면 인쇄(긴 쪽/짧은 쪽) 설정 가능)
  · "페이지 번호" 옵션을 켜면 인쇄되는 종이 위에 "n / 전체쪽수"가 덧씌워짐(원본 PDF는 그대로 유지)
  · 이 설정은 기억되어 Enter 즉시인쇄에도 그대로 이어서 적용됨
- 이전/다음 버튼(또는 방향키)으로 쪽 넘기기
- 왼쪽 북마크(목차) 목록은 PDF에 북마크가 있을 때만 나타나며, 클릭하면 해당 쪽으로 이동
  → 이 패널의 경계를 마우스로 드래그해서 넓히면, PDF 문서 폭은 그대로 유지된 채 창 전체 폭이 늘어남
- 파일은 보통 "연결 프로그램"으로 더블클릭해서 열지만, 필요하면 Ctrl+O로도 열 수 있고,
  PDF 파일을 창 위로 끌어다 놓아도(드래그 앤 드롭) 바로 열림
- 한글 파일(.hwp/.hwpx)을 창(문서 영역)에 끌어다 놓으면 PDF로 변환해서 새 문서로 열리고,
  페이지뷰(썸네일)에 놓으면 변환된 쪽들이 놓은 위치에 끼워짐 (Windows + 한컴오피스 + pywin32 필요)
- 왼쪽 패널 상단의 [북마크]/[페이지] 버튼으로 북마크 목록과 페이지 썸네일 그리드를 전환 가능
  · 페이지 썸네일 클릭: 단일 선택 / Ctrl+클릭: 다중 선택(토글) / Shift+클릭: 범위 선택
  · 선택한 썸네일을 드래그하면 파란 삽입선이 실시간으로 표시되며, 놓으면 그 위치로 순서 이동
  · Ctrl+C(복사) / Ctrl+X(잘라내기) / Ctrl+V(붙여넣기, 선택된 페이지 뒤에 삽입)
  · 주의: 페이지 순서를 바꾸거나 삭제하면 원본 PDF의 북마크(목차)가 가리키는 위치가
    실제 내용과 어긋날 수 있음(문서 구조를 바꾸는 편집 기능의 알려진 한계)

필요 라이브러리 (Windows, cmd/PowerShell에서 설치):
    pip install pymupdf PyQt5
    (선택) pip install pywin32   ← [HWP-PDF 변환] 및 한글 파일 끌어놓기 변환용. 한컴오피스 한글도 설치되어 있어야 함

실행:
    python MongPDFEditor.py

독립 실행 파일(.exe)로 만들고 싶으면:
    pip install pyinstaller
    pyinstaller --onefile --windowed MongPDFEditor.py
"""

import sys
import math
import random
import time
import os
import traceback
import tempfile
import shutil
import pymupdf as fitz  # PyMuPDF (오픈소스, MuPDF 기반)
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QLabel, QVBoxLayout, QHBoxLayout,
    QWidget, QPushButton, QFileDialog, QSplitter, QTreeWidget, QTreeWidgetItem,
    QScrollArea, QLineEdit, QShortcut, QScrollBar, QButtonGroup,
    QDialog, QSpinBox, QComboBox, QDialogButtonBox,
    QGroupBox, QMessageBox, QStackedWidget, QGridLayout, QMenu, QFontComboBox, QLayout,
    QInputDialog, QProgressDialog, QListWidget, QListWidgetItem, QAbstractItemView,
    QProgressBar, QAbstractSpinBox, QTextEdit, QPlainTextEdit, QToolButton, QAbstractButton,
    QFrame, QStyledItemDelegate, QColorDialog, QDoubleSpinBox, QSizePolicy
)
from PyQt5.QtGui import (
    QImage, QPixmap, QIntValidator, QKeySequence, QColor, QPainter, QPolygon,
    QPen, QLinearGradient, QRadialGradient, QBrush, QPainterPath, QPolygonF, QIcon, QFont, QPalette, QFontMetrics,
    QDesktopServices, QCursor
)
from PyQt5.QtCore import (
    Qt, QSettings, QTimer, QPoint, QPointF, QRectF, QRect, QEventLoop, QEvent,
    QPropertyAnimation, QEasingCurve, QUrl, QThread, pyqtSignal, QElapsedTimer, QSize, pyqtProperty,
    QStandardPaths
)
from PyQt5.QtPrintSupport import QPrinter, QPrinterInfo, QPrintDialog, QAbstractPrintDialog, QPrintEngine

MIN_ZOOM = 1.0   # 1.0 = 페이지 맞춤 (더 이상 축소 불가)
MAX_ZOOM = 5.0
ZOOM_STEP = 1.15
APP_TITLE = "Mong PDF Editor"
APP_VERSION = "1.65"  # 버그 수정/기능 추가마다 0.01씩 올린다 (1.00 → 1.01 → 1.02 ... 1.09 → 1.10)
LOGO_PNG_FILENAME = "logo.png"  # 이 이름으로 파일을 두면 자동으로 사용됨(없으면 도형 로고로 대체)
APP_ICON_FILENAME = "app_icon.png"  # 작업표시줄/제목표시줄 아이콘 (정사각형 권장, 없으면 아이콘 미설정)


# ======================================================================
#  테마 (색 구성표)
#  프레이즈 노트(Phrase Note) 라이트 테마 팔레트를 바탕으로 만든 파스텔 4종 + 무채색 1종.
#  화면의 모든 색은 현재 테마(THEME)에서 가져오므로, 메뉴 > 테마에서 바꾸면 바로 반영된다.
#    bg 창 바탕 / bg2 페이지 영역 / panel 버튼·상단 바 / panel2 사이드 패널 / line 테두리선
#    text 글자 / dim 보조 글자 / acc 포인트(선택된 버튼) / accInk 포인트 위 글자
#    sel 선택한 쪽의 테두리 / selBg 선택 배경(반투명)
# ======================================================================
THEMES = {
    "gray": {"label": "그레이 오트밀", "bg": "#f4f4f3", "bg2": "#e8e8e6", "panel": "#fcfcfb", "panel2": "#efefed",
             "line": "#dcdcd9", "text": "#262626", "dim": "#6b6b68", "acc": "#d3d3d0", "accInk": "#222222",
             "sel": "#5a5a58", "selBg": "rgba(110, 110, 108, 36)"},
    "cream": {"label": "크림 버터", "bg": "#f6f3ee", "bg2": "#ebe6dd", "panel": "#fffdf9", "panel2": "#f2eee7",
              "line": "#ddd5c9", "text": "#2b2620", "dim": "#7a6f62", "acc": "#f7c983", "accInk": "#4a2e05",
              "sel": "#e8a93f", "selBg": "rgba(247, 201, 131, 77)"},
    "mint": {"label": "민트 라떼", "bg": "#f4f4ee", "bg2": "#e8ebe2", "panel": "#fffdf9", "panel2": "#eff2ea",
             "line": "#d9ddcf", "text": "#26302b", "dim": "#66736b", "acc": "#b3e3cd", "accInk": "#123b2e",
             "sel": "#3a8a6f", "selBg": "rgba(179, 227, 205, 90)"},
    "blue": {"label": "블루베리 밀크", "bg": "#f3f6fb", "bg2": "#e6ecf5", "panel": "#fdfeff", "panel2": "#edf1f8",
             "line": "#d6deeb", "text": "#232a35", "dim": "#66707f", "acc": "#8fb9ec", "accInk": "#14304f",
             "sel": "#3f74b8", "selBg": "rgba(143, 185, 236, 71)"},
    "pink": {"label": "핑크 마카롱", "bg": "#faf3f5", "bg2": "#f1e3e8", "panel": "#fffdfd", "panel2": "#f7eaee",
             "line": "#ead6dc", "text": "#33242b", "dim": "#7d6770", "acc": "#f095bd", "accInk": "#4a1430",
             "sel": "#b8457c", "selBg": "rgba(240, 149, 189, 66)"},
}
DEFAULT_THEME = "gray"
THEME_ORDER = ["gray", "cream", "mint", "blue", "pink"]
THEME = {}          # 현재 테마 (내용만 바꿔 끼우므로 어디서든 THEME["키"]로 읽으면 된다)
THEME_KEY = DEFAULT_THEME


def _mix(c1: str, c2: str, t: float) -> str:
    """색 c1과 c2를 t(0~1) 비율로 섞은 '#rrggbb'."""
    a, b = QColor(c1), QColor(c2)
    return QColor(round(a.red() + (b.red() - a.red()) * t), round(a.green() + (b.green() - a.green()) * t),
                  round(a.blue() + (b.blue() - a.blue()) * t)).name()


def _rgba(c: str, alpha: int) -> str:
    q = QColor(c)
    return f"rgba({q.red()}, {q.green()}, {q.blue()}, {alpha})"


def set_theme(key: str):
    """현재 테마를 key로 바꾼다 (화면 갱신은 호출하는 쪽에서)."""
    global THEME_KEY
    if key not in THEMES:
        key = DEFAULT_THEME
    t = dict(THEMES[key])
    t["hover"] = _mix(t["panel"], t["bg2"], 0.55)
    t["pressed"] = t["bg2"]
    t["disabled_text"] = _mix(t["dim"], t["panel"], 0.45)
    t["page_border"] = _mix(t["line"], t["dim"], 0.5)
    t["handle"] = _rgba(t["dim"], 120)
    t["handle_hover"] = _rgba(t["dim"], 190)
    THEME.clear()
    THEME.update(t)
    THEME_KEY = key


def qss_compact_btn() -> str:
    T = THEME
    return f"""
        QPushButton {{
            padding: 3px 10px; color: {T['text']};
            border: 1px solid {T['line']}; border-radius: 8px; background-color: {T['panel']};
        }}
        QPushButton:hover {{ background-color: {T['hover']}; }}
        QPushButton:pressed {{ background-color: {T['pressed']}; }}
        QPushButton:disabled {{
            color: {T['disabled_text']}; background-color: {T['bg']}; border: 1px solid {T['line']};
        }}
    """


def qss_choice_btn(padding: str) -> str:
    """눌러서 고르는 버튼(Single/Two/Wide, 북마크/페이지): 선택되면 포인트 색."""
    T = THEME
    return f"""
        QPushButton {{
            padding: {padding}; font-weight: bold; color: {T['text']};
            border: 1px solid {T['line']}; border-radius: 8px; background-color: {T['panel']};
        }}
        QPushButton:hover {{ background-color: {T['hover']}; }}
        QPushButton:checked {{
            background-color: {T['acc']}; color: {T['accInk']}; border: 1px solid {T['acc']};
        }}
    """


def qss_line_edit() -> str:
    T = THEME
    return f"""
        QLineEdit {{
            padding: 3px 6px; color: {T['text']};
            border: 1px solid {T['line']}; border-radius: 8px; background-color: {T['bg']};
        }}
        QLineEdit:focus {{ border: 1px solid {T['sel']}; }}
    """


def qss_scrollbars(thickness: int = 8, track: str = "transparent") -> str:
    T = THEME
    r = thickness // 2
    return f"""
        QScrollBar:vertical {{ background: {track}; width: {thickness}px; margin: 0px; }}
        QScrollBar::handle:vertical {{ background: {T['handle']}; border-radius: {r}px; min-height: 24px; }}
        QScrollBar::handle:vertical:hover {{ background: {T['handle_hover']}; }}
        QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0px; border: none; }}
        QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: transparent; }}
        QScrollBar:horizontal {{ background: {track}; height: {thickness}px; margin: 0px; }}
        QScrollBar::handle:horizontal {{ background: {T['handle']}; border-radius: {r}px; min-width: 24px; }}
        QScrollBar::handle:horizontal:hover {{ background: {T['handle_hover']}; }}
        QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0px; border: none; }}
        QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{ background: transparent; }}
    """


def qss_app() -> str:
    """프로그램 전체에 적용되는 공통 스타일(메뉴·툴팁·대화상자 버튼·입력칸 등)."""
    T = THEME
    return f"""
        QToolTip {{ color: {T['text']}; background-color: {T['panel']}; border: 1px solid {T['line']}; padding: 3px 6px; }}
        QMenu {{ background-color: {T['panel']}; color: {T['text']}; border: 1px solid {T['line']}; border-radius: 8px; padding: 5px; }}
        QMenu::item {{ padding: 5px 22px 5px 32px; border-radius: 6px; }}
        QMenu::item:selected {{ background-color: {T['acc']}; color: {T['accInk']}; }}
        QMenu::item:disabled {{ color: {T['disabled_text']}; background: transparent; }}
        QMenu::separator {{ height: 1px; background: {T['line']}; margin: 5px 8px; }}
        QDialog, QMessageBox, QProgressDialog {{ background-color: {T['bg']}; }}
        /* 팝업창 공통 서식 — 모서리를 둥글린 묶음칸 + 또렷한 제목.
           여기만 고치면 모든 대화상자가 같이 따라온다. */
        QDialog QGroupBox {{
            border: 1px solid {T['line']}; border-radius: 10px;
            background-color: {T['panel2']};
            margin-top: 9px; padding: 12px 4px 4px 4px;
            font-weight: bold;
        }}
        QDialog QGroupBox::title {{
            subcontrol-origin: margin; subcontrol-position: top left;
            left: 12px; padding: 0 6px; color: {T['label']};
            background-color: {T['bg']};
        }}
        QDialog QRadioButton, QDialog QCheckBox {{ color: {T['text']}; spacing: 7px; }}
        QDialog QRadioButton::indicator, QDialog QCheckBox::indicator {{
            width: 15px; height: 15px;
            border: 1px solid {T['line']}; background-color: {T['panel']};
        }}
        QDialog QRadioButton::indicator {{ border-radius: 8px; }}
        QDialog QCheckBox::indicator {{ border-radius: 5px; }}
        QDialog QRadioButton::indicator:hover, QDialog QCheckBox::indicator:hover {{ border: 1px solid {T['sel']}; }}
        /* 고른 것은 안이 꽉 찬 동그라미. 테두리를 두껍게 주는 방식(가운데만 비는 모양)은
           Qt가 둥글기를 제대로 못 그려 네모로 나온다 — 그래서 채우는 쪽을 쓴다. */
        QDialog QRadioButton::indicator:checked, QDialog QCheckBox::indicator:checked {{
            border: 1px solid {T['sel']}; background-color: {T['sel']};
        }}
        QDialog QRadioButton:disabled, QDialog QCheckBox:disabled {{ color: {T['disabled_text']}; }}
        QDialog QPushButton, QMessageBox QPushButton {{
            padding: 4px 14px; color: {T['text']}; min-height: 20px;
            border: 1px solid {T['line']}; border-radius: 8px; background-color: {T['panel']};
        }}
        QDialog QPushButton:hover, QMessageBox QPushButton:hover {{ background-color: {T['hover']}; }}
        QDialog QPushButton:pressed, QMessageBox QPushButton:pressed {{ background-color: {T['pressed']}; }}
        QDialog QPushButton:default, QMessageBox QPushButton:default {{ border: 1px solid {T['sel']}; }}
        QDialog QPushButton:disabled {{ color: {T['disabled_text']}; background-color: {T['bg']}; }}
        QDialog QLineEdit, QDialog QSpinBox, QDialog QComboBox {{
            padding: 2px 6px; color: {T['text']}; border: 1px solid {T['line']}; border-radius: 6px; background-color: {T['panel']};
        }}
        QListWidget {{ background-color: {T['panel']}; border: 1px solid {T['line']}; border-radius: 6px; }}
        QListWidget::item:selected {{ background-color: {T['acc']}; color: {T['accInk']}; }}
        QProgressBar {{ border: 1px solid {T['line']}; border-radius: 6px; background: {T['panel']}; text-align: center; color: {T['text']}; }}
        QProgressBar::chunk {{ background-color: {T['acc']}; border-radius: 5px; }}
        QSplitter::handle {{ background-color: {T['line']}; }}
    """ + qss_scrollbars(10)


def apply_app_theme(app):
    """QApplication 전체(팔레트 + 공통 스타일)에 현재 테마를 입힌다."""
    T = THEME
    pal = QPalette(QColor(T["bg"]))
    pal.setColor(QPalette.Window, QColor(T["bg"]))
    pal.setColor(QPalette.WindowText, QColor(T["text"]))
    pal.setColor(QPalette.Base, QColor(T["panel"]))
    pal.setColor(QPalette.AlternateBase, QColor(T["panel2"]))
    pal.setColor(QPalette.ToolTipBase, QColor(T["panel"]))
    pal.setColor(QPalette.ToolTipText, QColor(T["text"]))
    pal.setColor(QPalette.Text, QColor(T["text"]))
    pal.setColor(QPalette.Button, QColor(T["panel"]))
    pal.setColor(QPalette.ButtonText, QColor(T["text"]))
    pal.setColor(QPalette.BrightText, QColor(255, 0, 0))
    pal.setColor(QPalette.Link, QColor(T["sel"]))
    pal.setColor(QPalette.Highlight, QColor(T["acc"]))
    pal.setColor(QPalette.HighlightedText, QColor(T["accInk"]))
    for role in (QPalette.Text, QPalette.WindowText, QPalette.ButtonText):
        pal.setColor(QPalette.Disabled, role, QColor(T["disabled_text"]))
    app.setPalette(pal)
    app.setStyleSheet(qss_app())


set_theme(DEFAULT_THEME)


# ======================================================================
#  동물 캐릭터 (메뉴 > 테마에서 선택)
#  animals/<키>_logo.png : 'MONG PDF EDITOR' 글자가 있는 그림 → 시작 스플래시
#  animals/<키>_body.png : 글자 없는 몸통 그림 → 창 아이콘, 프로그램 정보, 문서를 열기 전 빈 화면
#  (파일이 없으면 예전처럼 logo.png / app_icon.png / 도형 로고로 대신한다)
# ======================================================================
ANIMALS = [   # 설정창에 보이는 동물 (골든 리트리버·슈나우저·프렌치 불독·삼색 고양이·러시안 블루는 숨김, 그림 파일은 남겨 둠)
    ("pomeranian", "포메라니안"), ("maltese", "말티즈"),
    ("tabby_cat", "치즈 태비"), ("white_cat", "흰 고양이"), ("black_cat", "검은 고양이"),
]
ANIMAL_LABELS = dict(ANIMALS)
DEFAULT_ANIMAL = "pomeranian"
ANIMAL_DIR = "animals"


def saved_animal() -> str:
    key = QSettings("MongPDFEditor", "MongPDFEditor").value("animal", DEFAULT_ANIMAL)
    return key if key in ANIMAL_LABELS else DEFAULT_ANIMAL


def animal_pixmap(key: str, kind: str) -> QPixmap:
    """kind: 'logo'(글자 있음) 또는 'body'(글자 없음). 파일이 없으면 빈 QPixmap."""
    for folder in (ANIMAL_DIR, os.path.join("assets", ANIMAL_DIR)):  # 빌드본은 animals/, 저장소는 assets/animals/
        path = resource_path(os.path.join(folder, f"{key}_{kind}.png"))
        if os.path.isfile(path):
            return QPixmap(path)
    return QPixmap()


def animal_icon(key: str) -> QIcon:
    """몸통 그림을 정사각형 캔버스 가운데에 놓아 창 아이콘으로 쓴다 (비율 유지)."""
    pix = animal_pixmap(key, "body")
    if pix.isNull():
        path = resource_path(APP_ICON_FILENAME)
        return QIcon(path) if os.path.isfile(path) else QIcon()
    side = max(pix.width(), pix.height())
    canvas = QPixmap(side, side)
    canvas.fill(Qt.transparent)
    p = QPainter(canvas)
    p.drawPixmap((side - pix.width()) // 2, (side - pix.height()) // 2, pix)
    p.end()
    return QIcon(canvas)


# ======================================================================
#  동물 애니메이션 (그림 한 장을 통째로 움직이는 방식)
#    · 숨쉬기: 아주 살짝 커졌다 작아졌다 (3.2초 주기)
#    · 깜빡: 3~5.2초마다 눈 감은 그림(<동물>_body_closed.png)을 0.13초 보여줌, 4번에 1번은 두 번 연속
#    · 콩: 6.5초마다 제자리에서 한 번 뛰기     · 갸웃: 그림을 누르면 좌우로 기울었다 돌아옴
# ======================================================================
def _keyframes(t: float, frames):
    """frames: [(시각 0~1, 값...), ...]. 구간마다 부드럽게(smoothstep) 이어서 값 튜플을 돌려준다."""
    t = max(0.0, min(1.0, t))
    for (t0, *v0), (t1, *v1) in zip(frames, frames[1:]):
        if t <= t1:
            u = 0.0 if t1 == t0 else (t - t0) / (t1 - t0)
            u = u * u * (3 - 2 * u)
            return tuple(a + (b - a) * u for a, b in zip(v0, v1))
    return tuple(frames[-1][1:])


# (시각, 위로 이동 px, 가로 배율, 세로 배율, 그림자 배율)
HOP_FRAMES = [(0, 0, 1, 1, 1), (0.18, 0, 1.06, 0.90, 1), (0.45, 34, 0.97, 1.04, 0.6),
              (0.72, 0, 1.07, 0.92, 1.1), (0.86, 0, 0.99, 1.02, 1), (1, 0, 1, 1, 1)]
TILT_FRAMES = [(0, 0), (0.25, -9), (0.55, 7), (0.80, -2), (1, 0)]           # (시각, 회전 각도)
# 스플래시 등장: (시각, 아래로 이동 px, 가로 배율, 세로 배율, 불투명도)


class PetWidget(QWidget):
    """동물 그림이 숨쉬고, 깜빡이고, 가끔 콩 뛰고, 누르면 갸웃하는 위젯."""
    HOP_MS, TILT_MS, BLINK_MS = 750, 900, 130
    clicked = pyqtSignal()

    def __init__(self, height: int = 220, hop: bool = True, parent=None):
        super().__init__(parent)
        self._h = height
        self._hop_enabled = hop
        self._open = self._closed = QPixmap()
        self._clock = QElapsedTimer()
        self._clock.start()
        self._hop_at = self._tilt_at = -10 ** 9
        self._blink_until = 0
        self._next_blink = 2500
        self._next_hop = 6500
        self._timer = QTimer(self)
        self._timer.setInterval(16)
        self._timer.timeout.connect(self._tick)
        self.setCursor(Qt.PointingHandCursor)

    def set_animal(self, key: str):
        def scaled(pm):
            return pm if pm.isNull() else pm.scaledToHeight(min(pm.height(), self._h), Qt.SmoothTransformation)
        self._open = scaled(animal_pixmap(key, "body"))
        self._closed = scaled(animal_pixmap(key, "body_closed"))
        w = self._open.width() if not self._open.isNull() else 0
        h = self._open.height() if not self._open.isNull() else 0
        self.setFixedSize(w + 40, h + 56 if self._hop_enabled else h + 24)  # 위로 뛰는 여유 + 그림자 자리
        self._anchor_cache = None
        self.update()

    BUBBLE_GAP = 17.5   # 말풍선 꼬리 끝 ~ 그림의 가장 가까운 부분 사이 거리(px) — 검은 고양이 기준

    def bubble_anchor(self) -> QPoint:
        """말풍선 꼬리 끝이 올 자리 (이 위젯 좌표).
        동물마다 포즈·귀 모양이 달라 '그림 왼쪽 위 모서리' 기준으로 두면 틈이 제각각이므로,
        머리 왼쪽 위 멀리서 오른쪽 아래(대각선)로 다가오다가 그림의 가장 가까운 불투명한 점까지의
        거리가 BUBBLE_GAP이 되는 지점을 꼬리 끝으로 삼는다. (그림마다 한 번만 계산)"""
        if self._open.isNull():
            return QPoint(0, 0)
        if self._anchor_cache is None:
            img = self._open.toImage()
            iw, ih = img.width(), img.height()
            step = 1 if ih <= 120 else 2
            pts = []
            for y in range(0, ih, step):
                for x in range(0, iw, step):
                    if img.pixelColor(x, y).alpha() > 40:
                        pts.append((x, y))
            if not pts:
                self._anchor_cache = (0.0, 0.0)
            else:
                top = min(y for _, y in pts)
                bottom = max(y for _, y in pts)
                head = [(x, y) for x, y in pts if y < top + (bottom - top) * 0.45]
                head_left = min(x for x, _ in head)
                near = [(x, y) for x, y in pts if x < head_left + 80 and y < top + 80]
                g2 = self.BUBBLE_GAP ** 2
                ax, ay = head_left - 60.0, top - 60.0
                for _ in range(200):
                    if min((x - ax) ** 2 + (y - ay) ** 2 for x, y in near) <= g2:
                        break
                    ax += 1
                    ay += 1
                self._anchor_cache = (ax, ay)
        pw, ph = self._open.width(), self._open.height()
        x0 = self.width() / 2 - pw / 2
        y0 = self.height() - 14 - ph
        ax, ay = self._anchor_cache
        return QPoint(round(x0 + ax), round(y0 + ay))

    def has_image(self) -> bool:
        return not self._open.isNull()

    def showEvent(self, e):
        self._timer.start()
        super().showEvent(e)

    def hideEvent(self, e):
        self._timer.stop()
        super().hideEvent(e)

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            self._tilt_at = self._clock.elapsed()
            self.clicked.emit()
        super().mousePressEvent(e)

    def _tick(self):
        now = self._clock.elapsed()
        if now >= self._next_blink:
            self._blink_until = now + self.BLINK_MS
            double = random.random() < 0.25
            self._next_blink = now + (self.BLINK_MS + 160 if double else random.randint(3000, 5200))
        busy = now - self._tilt_at < self.TILT_MS
        if self._hop_enabled and now >= self._next_hop:
            if not busy:
                self._hop_at = now
            self._next_hop = now + 6500
        self.update()

    def paintEvent(self, e):
        if self._open.isNull():
            return
        now = self._clock.elapsed()
        p = QPainter(self)
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        p.setRenderHint(QPainter.Antialiasing)
        pw, ph = self._open.width(), self._open.height()
        base_x, base_y = self.width() / 2, self.height() - 14   # 발 아래 가운데
        lift, sx, sy, shadow = 0.0, 1.0, 1.0, 1.0
        angle = 0.0
        if now - self._hop_at < self.HOP_MS:
            lift, sx, sy, shadow = _keyframes((now - self._hop_at) / self.HOP_MS, HOP_FRAMES)
        elif now - self._tilt_at < self.TILT_MS:
            (angle,) = _keyframes((now - self._tilt_at) / self.TILT_MS, TILT_FRAMES)
        else:
            b = (1 - math.cos(now / 3200.0 * 2 * math.pi)) / 2      # 숨쉬기 0→1→0
            sx, sy, shadow = 1 + 0.025 * b, 1 - 0.025 * b, 1 + 0.04 * b
        # 그림자
        sw = pw * 0.55 * shadow
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(0, 0, 0, 34))
        p.drawEllipse(QRectF(base_x - sw / 2, base_y - 6, sw, 12))
        # 그림 (발 아래 가운데를 기준으로 늘이고 기울임)
        p.translate(base_x, base_y - lift)
        p.rotate(angle)
        p.scale(sx, sy)
        pm = self._closed if (now < self._blink_until and not self._closed.isNull()) else self._open
        p.drawPixmap(QPointF(-pw / 2, -ph), pm)
        p.end()


def install_menu_fade(menu, ms_in: int = 600):
    """메뉴가 나타날 때 서서히 밝아지게(페이드인) 한다. (사라질 때의 페이드아웃은 FadeMenu가 맡음)

    주의: Windows는 '메뉴 애니메이션' 시스템 설정을 따라 Qt가 자체 효과(위에서 펼쳐지기/페이드)를
    먼저 보여준 뒤 진짜 메뉴로 바꿔 끼우는데, 이때 한 프레임 깜빡이고 우리 페이드인도 덮어쓴다.
    그래서 Qt 자체 메뉴 효과는 끄고 여기서 직접 처리한다."""
    QApplication.setEffectEnabled(Qt.UI_AnimateMenu, False)
    QApplication.setEffectEnabled(Qt.UI_FadeMenu, False)
    menu.winId()  # 창을 미리 만들어 두어야 처음 뜨기 전에 투명도 0이 확실히 먹힌다
    anim_in = QPropertyAnimation(menu, b"windowOpacity", menu)
    anim_in.setDuration(ms_in)
    anim_in.setStartValue(0.0)
    anim_in.setEndValue(1.0)
    anim_in.setEasingCurve(QEasingCurve.OutCubic)
    menu._fade_in_anim = anim_in   # 메뉴가 살아 있는 동안 애니메이션 객체가 사라지지 않도록 붙들어 둔다

    def on_show():
        anim_in.stop()
        if not getattr(menu, "fade_enabled", True):   # 페이드 없이 바로 보이기
            menu.setWindowOpacity(1.0)
            return
        # 화면에 그려지기 전에(aboutToShow) 투명하게 만들고 바로 밝히기 시작
        menu.setWindowOpacity(0.0)
        anim_in.start()

    menu.aboutToShow.connect(on_show)


class FadeMenu(QMenu):
    """사라질 때 페이드아웃하는 메뉴.
    메뉴가 닫히기 직전에 같은 자리·같은 모습의 '잔상' 창을 띄우고, 잔상이 화면에 확실히 나온 다음
    진짜 메뉴를 닫은 뒤 잔상만 흐려지게 한다.

    깜빡임 방지 요점 (Windows에서 가끔 한 번 깜빡이던 원인):
    · 잔상 창을 그때그때 '새로 띄우면' 화면에 실제로 나오기까지 한두 프레임이 걸리는데,
      그 사이 진짜 메뉴가 먼저 사라지면 빈 화면이 잠깐 보인다 → 타이밍에 따라 '가끔' 깜빡임.
    · 그래서 잔상 창은 처음부터 화면 밖에 투명(0)하게 띄워 둔 채로 두고(숨기지 않음),
      쓸 때는 그림만 바꿔 그 자리로 옮긴 뒤 불투명하게 만든다.
    · 진짜 메뉴 닫기는 미루지 않는다 — 미루면 대화상자가 열릴 때처럼 Qt가 '떠 있는 메뉴를 모두 닫을
      때까지' 반복하는 곳에서 끝나지 않고 멈춰 버린다."""

    PARK = QPoint(-32000, -32000)   # 쉬는 동안 잔상 창을 둘 화면 밖 위치

    def __init__(self, parent=None, ms_out: int = 100):
        super().__init__(parent)
        self.fade_enabled = True   # False면 페이드 없이 바로 뜨고 바로 사라짐 (열 때마다 정해서 연다)
        g = self._ghost = QLabel()
        g.setWindowFlags(Qt.ToolTip | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint
                         | Qt.WindowTransparentForInput | Qt.WindowDoesNotAcceptFocus)
        g.setAttribute(Qt.WA_TranslucentBackground)
        g.setAttribute(Qt.WA_TransparentForMouseEvents)
        g.setAttribute(Qt.WA_ShowWithoutActivating)
        g.setAttribute(Qt.WA_QuitOnClose, False)   # 늘 떠 있는 창이지만, 이것 때문에 프로그램이 안 꺼지는 일은 없게
        g.setStyleSheet("background: transparent; border: none;")
        self._ghost_anim = QPropertyAnimation(g, b"windowOpacity", g)
        self._ghost_anim.setDuration(ms_out)
        self._ghost_anim.setEndValue(0.0)
        self._ghost_anim.setEasingCurve(QEasingCurve.InCubic)
        self._ghost_anim.finished.connect(self._park_ghost)
        self._ghost_ready = False
        # 마우스를 올린 항목 앞(왼쪽 여백)에 고른 친구의 발바닥을 직접 그려 넣는다.
        # (메뉴 아이콘 기능을 쓰면 크기가 작게 고정되고 폭이 흔들려서, 여백을 미리 두고 그 위에 그림)
        self._paw = QPixmap()
        self.hovered.connect(lambda _a: self.update())

    PAW_SIZE = 18

    def set_paw(self, key: str):
        pm = animal_pixmap(key, "paw")
        self._paw = QPixmap() if pm.isNull() else pm.scaled(self.PAW_SIZE * 2, self.PAW_SIZE * 2,
                                                             Qt.KeepAspectRatio, Qt.SmoothTransformation)

    def paintEvent(self, e):
        super().paintEvent(e)
        a = self.activeAction()
        if self._paw.isNull() or a is None or a.isSeparator() or not a.isEnabled():
            return
        r = self.actionGeometry(a)
        p = QPainter(self)
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        sz = self.PAW_SIZE
        p.drawPixmap(QRectF(r.left() + 6, r.center().y() - sz / 2 + 1, sz, sz), self._paw, QRectF(self._paw.rect()))
        p.end()

    def _ensure_ghost(self):
        """잔상 창을 화면 밖에 투명하게 '띄워 둔' 상태로 준비 (한 번만)."""
        if self._ghost_ready:
            return
        g = self._ghost
        g.resize(1, 1)
        g.move(self.PARK)
        g.setWindowOpacity(0.0)
        g.show()
        self._ghost_ready = True

    def _park_ghost(self):
        g = self._ghost
        g.setWindowOpacity(0.0)
        g.move(self.PARK)

    def showEvent(self, e):
        self._ensure_ghost()
        super().showEvent(e)

    def setVisible(self, visible):
        if not visible and self.fade_enabled and self.isVisible() and not self.geometry().isEmpty():
            g = self._ghost
            self._ensure_ghost()
            self._ghost_anim.stop()
            g.setWindowOpacity(0.0)
            g.setPixmap(self.grab())
            g.setGeometry(self.geometry())
            g.repaint()                              # 투명한 채로 새 모습을 먼저 그려 두고
            g.setWindowOpacity(self.windowOpacity())  # 그다음 보이게
            g.raise_()
            super().setVisible(False)                # 잔상이 이미 화면에 있으니 진짜 메뉴는 바로 닫는다
            self._ghost_anim.setStartValue(g.windowOpacity())
            self._ghost_anim.start()
            return
        super().setVisible(visible)


def attach_paw_bar(progress, key: str):
    """QProgressDialog의 기본 막대를 발자국 막대로 바꾼다 (바꾸면 범위가 0~100으로 초기화되므로 되살림)."""
    mn, mx, val = progress.minimum(), progress.maximum(), progress.value()
    progress.setBar(PawProgressBar(key))
    progress.setRange(mn, mx)
    if val >= mn:
        progress.setValue(val)
    progress.setMinimumWidth(340)
    # 취소 버튼 아래 여백: QProgressDialog는 버튼을 기본 높이로 가정하고 배치하는데, 이 앱의 버튼은
    # 테마 스타일(여백·최소 높이) 때문에 더 커서 상자 바닥에 붙어 버린다 → 그만큼 상자를 늘려 둔다.
    progress.setMinimumHeight(progress.sizeHint().height() + 12)


class PawProgressBar(QProgressBar):
    """진행창용 막대: 고른 동물의 발바닥이 총총 걸어가다가 가끔 멈칫하고 다시 걷는다 (간격·쉬는 시간은 매번 조금씩 랜덤).
    가장 최근 발자국 4개는 늘 선명하고, 다섯 번째가 찍히는 순간 가장 오래된 것부터 하나씩 흐려지며 사라진다
    (사라지는 중인 것까지 합쳐 화면에는 최대 5개). 끝까지 가면 처음부터. 그 아래 얇은 진행 막대."""
    STRIDE = 17          # 걸음 사이 가로 간격(px) — 아주 가깝게 (±2px 흔들림)
    PAW = 18
    FADE_MS = 800        # 사라지는 데 걸리는 시간 (천천히)
    FADE_IN_MS = 380     # 나타나는 데 걸리는 시간 (천천히)
    KEEP = 4             # 늘 선명하게 남는 발자국 수
    MAX_SHOWN = 5        # 사라지는 중인 것까지 합친 최대 개수

    def __init__(self, key: str, parent=None):
        super().__init__(parent)
        pm = animal_pixmap(key, "paw")
        self._paw = QPixmap() if pm.isNull() else pm.scaled(self.PAW * 2, self.PAW * 2, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        self._glow = self._make_glow(self._paw, QColor(THEME["sel"]))
        self._clock = QElapsedTimer()
        self._clock.start()
        self._steps = []          # [{x, y, born, fade_at(None=안 사라짐)}]
        self._next_step = 200
        self._n = 0               # 지금까지 찍은 걸음 수 (왼발/오른발 번갈아)
        self._timer = QTimer(self)
        self._timer.setInterval(33)
        self._timer.timeout.connect(self._tick)
        self.setTextVisible(False)
        self.setMinimumWidth(260)
        self.setFixedHeight(54)

    @staticmethod
    def _make_glow(paw: QPixmap, color: QColor) -> QPixmap:
        """발바닥 모양을 테마 색으로 칠해 여러 번 살짝씩 비켜 겹쳐 그린, 은은하게 번지는 테두리용 그림."""
        if paw.isNull():
            return QPixmap()
        pad = 8
        sil = QPixmap(paw.size())
        sil.fill(Qt.transparent)
        q = QPainter(sil)
        q.drawPixmap(0, 0, paw)
        q.setCompositionMode(QPainter.CompositionMode_SourceIn)
        q.fillRect(sil.rect(), color)
        q.end()
        out = QPixmap(paw.width() + pad * 2, paw.height() + pad * 2)
        out.fill(Qt.transparent)
        q = QPainter(out)
        q.setRenderHint(QPainter.SmoothPixmapTransform)
        for r, op in ((5, 0.05), (3.5, 0.08), (2, 0.12)):
            q.setOpacity(op)
            for dx, dy in ((r, 0), (-r, 0), (0, r), (0, -r), (r * 0.7, r * 0.7), (-r * 0.7, r * 0.7),
                           (r * 0.7, -r * 0.7), (-r * 0.7, -r * 0.7)):
                q.drawPixmap(QPointF(pad + dx, pad + dy), sil)
        q.end()
        return out

    def _tick(self):
        now = self._clock.elapsed()
        # 다 사라진 발자국은 정리
        self._steps = [st for st in self._steps
                       if st["fade_at"] is None or now < st["fade_at"] + self.FADE_MS]
        if now >= self._next_step:
            alive = [st for st in self._steps if st["fade_at"] is None]
            last_x = alive[-1]["x"] if alive else (self._steps[-1]["x"] if self._steps else None)
            x = 14 if last_x is None else last_x + self.STRIDE + random.uniform(-2, 2)
            if x > self.width() - 14:                     # 끝까지 왔으면 남은 걸 지우고 처음부터
                for i, st in enumerate(alive):
                    st["fade_at"] = now + i * 60
                x = 14
                alive = []
            self._n += 1
            y = (13 if self._n % 2 else 27) + random.uniform(-1.5, 1.5)
            self._steps.append({"x": x, "y": y, "born": now, "fade_at": None,
                                "rot": 90 + random.uniform(-8, 8)})
            alive.append(self._steps[-1])
            while len(alive) > self.KEEP:                 # 다섯 번째가 찍히면 가장 오래된 것부터 흐려지기 시작
                alive.pop(0)["fade_at"] = now
            while len(self._steps) > self.MAX_SHOWN:      # 5개를 넘으면 가장 오래된(사라지는 중인) 것은 바로 정리
                self._steps.pop(0)
            # 다음 걸음까지 (천천히): 보통은 0.24~0.4초, 가끔 느릿하게 0.45~0.6초, 가끔 멈칫 0.8~1.5초
            r = random.random()
            if r < 0.16:
                gap = random.randint(800, 1500)
            elif r < 0.32:
                gap = random.randint(450, 600)
            else:
                gap = random.randint(240, 400)
            self._next_step = now + gap
        self.update()

    def sizeHint(self):
        return QSize(300, 64)

    def minimumSizeHint(self):
        return QSize(260, 64)

    def showEvent(self, e):
        self._timer.start()
        super().showEvent(e)

    def hideEvent(self, e):
        self._timer.stop()
        super().hideEvent(e)

    def paintEvent(self, e):
        T = THEME
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        w = self.width()
        # 발자국
        if not self._paw.isNull():
            now = self._clock.elapsed()
            for st in self._steps:
                u = min(1.0, (now - st["born"]) / self.FADE_IN_MS)   # 천천히 나타남 (살짝 크게 → 제자리)
                u = u * u * (3 - 2 * u)
                sc = 1.12 - 0.12 * u
                op = u
                sharp = st["fade_at"] is None              # 가장 앞서 있는 4개 (아직 사라지지 않는 것)
                if not sharp and now >= st["fade_at"]:
                    f = min(1.0, (now - st["fade_at"]) / self.FADE_MS)
                    op *= 1 - f * f * (3 - 2 * f)            # 천천히 사라짐
                if op <= 0.01:
                    continue
                p.save()
                p.translate(st["x"], st["y"])
                p.rotate(st["rot"])   # 발가락이 오른쪽(가는 방향)을 보게, 걸음마다 살짝 다른 각도
                s_ = sc * self.PAW / self._paw.width()
                p.scale(s_, s_)
                if sharp and not self._glow.isNull():       # 앞선 4개: 테마 색으로 은은하게 빛나는 테두리
                    p.setOpacity(op * 0.8)
                    p.drawPixmap(QPointF(-self._glow.width() / 2, -self._glow.height() / 2), self._glow)
                p.setOpacity(op)
                p.drawPixmap(QPointF(-self._paw.width() / 2, -self._paw.height() / 2), self._paw)
                p.restore()
        # 진행 막대 (끝을 알 수 없는 작업이면 막대 없이 발자국만)
        track = QRectF(0, self.height() - 8, w, 6)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(T["bg2"]))
        p.drawRoundedRect(track, 3, 3)
        if self.maximum() > self.minimum():
            frac = (self.value() - self.minimum()) / (self.maximum() - self.minimum())
            if frac > 0:
                p.setBrush(QColor(T["sel"] if THEME_KEY == "gray" else T["acc"]))
                p.drawRoundedRect(QRectF(0, track.y(), max(6.0, w * frac), 6), 3, 3)
        p.end()


def resource_path(relative_path: str) -> str:
    """스크립트로 직접 실행하든, PyInstaller로 빌드된 exe로 실행하든
    같은 방식으로 리소스 파일(예: logo.png)의 실제 경로를 찾아준다."""
    base_path = getattr(sys, "_MEIPASS", None)
    if base_path is None:
        base_path = os.path.abspath(os.path.dirname(__file__))
    return os.path.join(base_path, relative_path)


class PannableLabel(QLabel):
    """페이지 이미지를 표시하고, 확대 상태에서 클릭+드래그로 이동(패닝)하거나, 평범한 클릭은 콜백으로 알리는 라벨.
    (Single 모드 + 페이지 맞춤 상태에서는) 텍스트를 드래그로 선택해서 Ctrl+C로 복사할 수도 있다."""

    def __init__(self, scroll_area: QScrollArea, on_click=None):
        super().__init__()
        self.scroll_area = scroll_area
        self._on_click = on_click
        self.setAlignment(Qt.AlignCenter)
        self.setStyleSheet("background: transparent;")  # 이미지 없을 때 흰 조각이 남지 않도록
        self._dragging = False
        self._drag_start = None
        self._h_start = 0
        self._v_start = 0
        self._press_pos = None
        self._moved = False
        self.setCursor(Qt.ArrowCursor)

        # ---- 텍스트 선택 ----
        # [(QRectF(픽셀 좌표), 단어 텍스트, page_idx, block_no, line_no), ...] — 읽는 순서 그대로.
        # 페이지를 다시 그릴 때마다(줌 배율이 바뀌거나 다른 페이지로 넘어갈 때마다) 통째로 교체된다.
        self._selectable_words = []
        # 위 목록과 같은 순서로 [(page_idx, (x0, y0, x1, y1) PDF 좌표), ...].
        # 가리기/지우기/바꾸기는 화면 픽셀이 아니라 PDF 좌표로 해야 하므로 같이 들고 있는다.
        self._word_pdf = []
        self.on_context_menu = None      # 우클릭 메뉴는 메인 창이 띄운다 (라벨은 위치만 알려줌)
        # ---- 영역 가리기 모드 ----
        self._region_mode = False
        self._region_map = None          # (page_idx, scale) — 화면 픽셀 -> PDF 좌표 환산 기준
        self._region_rect = None         # 드래그 중인 네모 (화면 픽셀)
        self.on_region_done = None       # 네모를 다 그리면 메인 창이 처리한다
        self._selecting = False
        self._sel_start_idx = None
        self._sel_end_idx = None
        self._cursor_over_word = False
        self._pending_text_select_start = None  # 클릭인지 드래그(텍스트선택)인지 임계값 넘기 전까지 보류

        # ---- 링크 ----
        # [(QRectF(픽셀 좌표), kind, target), ...] — kind는 "goto"(내부 페이지 이동) 또는
        # "uri"(외부 URL). 페이지를 다시 그릴 때마다 통째로 교체된다.
        self._link_regions = []
        self.setMouseTracking(True)  # 버튼을 안 누르고 있어도 mouseMoveEvent가 오도록(링크 위 손가락 커서용)

        # ---- 검색 결과 하이라이트 ----
        self._search_highlight = None  # QRectF(픽셀 좌표) 또는 None

    def is_scrollable(self) -> bool:
        return (
            self.scroll_area.horizontalScrollBar().maximum() > 0
            or self.scroll_area.verticalScrollBar().maximum() > 0
        )

    def update_cursor(self):
        if self._dragging:
            return
        if self.is_scrollable():
            # 확대 상태: 글자 위면 선택용 I빔, 여백이면 이동용 손바닥
            self.setCursor(Qt.IBeamCursor if self._cursor_over_word else Qt.OpenHandCursor)
        elif self._selectable_words:
            self.setCursor(Qt.IBeamCursor)
        else:
            self.setCursor(Qt.ArrowCursor)

    def _word_under(self, pos: QPointF) -> bool:
        """pos가 어떤 단어 영역 '안'(살짝 여유 포함)에 있는지. 가장 가까운 단어를 찾는
        _word_index_at과 달리 엄격하게 판정 — 확대 상태에서 글자 위/여백을 가르는 용도."""
        for rect, _t, _p, _b, _l in self._selectable_words:
            if rect.adjusted(-1, -1, 1, 1).contains(pos):
                return True
        return False

    # ---------- 텍스트 선택 ----------
    def set_selectable_words(self, words, word_pdf=None):
        """words: [(QRectF(픽셀 좌표), 텍스트, page_idx, block_no, line_no), ...]. 빈 리스트면 이 페이지에서는
        텍스트 선택 기능 자체를 끈다(Wide 모드 등 좌표 매핑이 명확하지 않은 경우).
        word_pdf: 같은 순서의 [(page_idx, (x0, y0, x1, y1) PDF 좌표), ...] — 가리기/지우기용."""
        self._selectable_words = words
        self._word_pdf = word_pdf or []
        self.clear_text_selection()
        self.update_cursor()

    # ---------- 영역 가리기 모드 ----------
    def set_region_map(self, region_map):
        """(page_idx, scale) — 화면 픽셀을 PDF 좌표로 되돌리는 기준. None이면 영역 모드 사용 불가."""
        self._region_map = region_map

    def set_region_mode(self, on: bool):
        self._region_mode = bool(on) and self._region_map is not None
        self._region_rect = None
        self.setCursor(Qt.CrossCursor if self._region_mode else Qt.ArrowCursor)
        self.update()

    def region_pdf_rect(self):
        """드래그로 그린 네모를 PDF 좌표로 (page_idx, (x0, y0, x1, y1)). 너무 작으면 None."""
        if not self._region_rect or not self._region_map:
            return None
        page_idx, scale = self._region_map
        r = self._region_rect.normalized()
        if r.width() < 4 or r.height() < 4 or scale <= 0:
            return None
        return (page_idx, (r.left() / scale, r.top() / scale,
                           r.right() / scale, r.bottom() / scale))

    def selected_pdf_rects(self):
        """선택된 단어들의 PDF 좌표 영역 목록 [(page_idx, (x0, y0, x1, y1)), ...]."""
        if not self.has_text_selection() or not self._word_pdf:
            return []
        lo, hi = sorted((self._sel_start_idx, self._sel_end_idx))
        return [self._word_pdf[i] for i in range(lo, hi + 1) if i < len(self._word_pdf)]

    def selected_text(self) -> str:
        """선택된 글자를 한 줄 문자열로 (바꾸기 대화상자의 기본값으로 쓴다)."""
        if not self.has_text_selection():
            return ""
        lo, hi = sorted((self._sel_start_idx, self._sel_end_idx))
        return " ".join(w[1] for w in self._selectable_words[lo:hi + 1])

    def contextMenuEvent(self, event):
        if self.on_context_menu:
            self.on_context_menu(event.globalPos())
        else:
            super().contextMenuEvent(event)

    def clear_text_selection(self):
        changed = self._sel_start_idx is not None or self._sel_end_idx is not None
        self._sel_start_idx = None
        self._sel_end_idx = None
        if changed:
            self.update()

    def has_text_selection(self) -> bool:
        return self._sel_start_idx is not None and self._sel_end_idx is not None

    def _word_index_at(self, pos: QPointF):
        if not self._selectable_words:
            return None
        # 1순위: 정확히 그 단어의 영역 안
        for i, (rect, _text, _p, _b, _l) in enumerate(self._selectable_words):
            if rect.contains(pos):
                return i
        # 2순위: 같은 줄(세로 범위가 겹치는) 단어 중 가로로 가장 가까운 것
        best_i, best_d = None, None
        for i, (rect, _text, _p, _b, _l) in enumerate(self._selectable_words):
            if rect.top() - 3 <= pos.y() <= rect.bottom() + 3:
                d = abs(pos.x() - rect.center().x())
                if best_d is None or d < best_d:
                    best_d, best_i = d, i
        if best_i is not None:
            return best_i
        # 3순위: 그래도 없으면 전체에서 중심점이 가장 가까운 단어
        for i, (rect, _text, _p, _b, _l) in enumerate(self._selectable_words):
            c = rect.center()
            dist = (c.x() - pos.x()) ** 2 + (c.y() - pos.y()) ** 2
            if best_d is None or dist < best_d:
                best_d, best_i = dist, i
        return best_i

    def copy_selected_text(self):
        if not self.has_text_selection():
            return
        lo, hi = sorted((self._sel_start_idx, self._sel_end_idx))
        parts = []
        prev_key = None
        for rect, text, page_idx, block_no, line_no in self._selectable_words[lo:hi + 1]:
            key = (page_idx, block_no, line_no)  # page_idx도 포함 — Two 모드에서 페이지 경계는 항상 줄바꿈
            if prev_key is not None:
                parts.append("\n" if key != prev_key else " ")
            parts.append(text)
            prev_key = key
        QApplication.clipboard().setText("".join(parts))

    # ---------- 링크 ----------
    def set_link_regions(self, regions):
        """regions: [(QRectF(픽셀 좌표), kind, target, page_idx), ...]"""
        self._link_regions = regions

    def _link_at(self, pos: QPointF):
        for rect, kind, target, _page_idx in self._link_regions:
            if rect.contains(pos):
                return kind, target
        return None

    # ---------- 검색 하이라이트 ----------
    def set_search_highlight(self, rect):
        """rect: QRectF(픽셀 좌표) 또는 None(하이라이트 없음)"""
        if rect != self._search_highlight:
            self._search_highlight = rect
            self.update()

    def paintEvent(self, event):
        super().paintEvent(event)
        painter = QPainter(self)
        painter.setPen(Qt.NoPen)
        if self._search_highlight is not None:
            painter.setBrush(QColor(255, 196, 0, 110))  # 반투명 주황색 — 검색 결과 강조
            painter.drawRect(self._search_highlight)
        if self.has_text_selection():
            lo, hi = sorted((self._sel_start_idx, self._sel_end_idx))
            painter.setBrush(QColor(76, 141, 255, 90))  # 반투명 파란색 형광펜 느낌
            for rect, _text, _p, _b, _l in self._selectable_words[lo:hi + 1]:
                painter.drawRect(rect)
        if self._region_rect is not None:          # 드래그로 그리는 중인 점선 네모
            r = self._region_rect.normalized()
            painter.setBrush(QColor(76, 141, 255, 50))
            painter.drawRect(r)
            pen = QPen(QColor(THEME["sel"]), 1.4)
            pen.setStyle(Qt.DashLine)
            painter.setPen(pen)
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(r)
        painter.end()

    def mousePressEvent(self, event):
        if self._region_mode and event.button() == Qt.LeftButton:
            # 영역 가리기 모드에서는 텍스트 선택도 화면 이동도 하지 않는다 (네모만 그린다)
            self._region_rect = QRectF(QPointF(event.pos()), QPointF(event.pos()))
            self.update()
            return
        if event.button() == Qt.LeftButton:
            self._press_pos = event.pos()
            self._moved = False
            over_word = bool(self._selectable_words) and self._word_under(QPointF(event.pos()))
            if self.is_scrollable() and not over_word:
                self._dragging = True
                self._drag_start = event.globalPos()
                self._h_start = self.scroll_area.horizontalScrollBar().value()
                self._v_start = self.scroll_area.verticalScrollBar().value()
                self.setCursor(Qt.ClosedHandCursor)
            elif self._selectable_words:
                # (확대 상태에서도 글자 위에서 누르면 여기로 온다 — 글자 위=선택, 여백=이동)
                # 이 시점엔 아직 클릭인지 드래그(텍스트 선택)인지 모른다 — mouseMoveEvent에서
                # 이동 임계값을 넘는 순간에야 실제 선택을 시작한다(Two 모드의 페이지 클릭-선택과
                # 겹치지 않도록: 드래그 없는 단순 클릭은 여전히 페이지 선택으로 처리됨).
                self._pending_text_select_start = self._word_index_at(QPointF(event.pos()))
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._region_mode:
            if self._region_rect is not None:
                self._region_rect.setBottomRight(QPointF(event.pos()))
                self.update()
            return
        if self._press_pos is not None and (event.pos() - self._press_pos).manhattanLength() > 4:
            self._moved = True
        if self._dragging:
            delta = event.globalPos() - self._drag_start
            self.scroll_area.horizontalScrollBar().setValue(self._h_start - delta.x())
            self.scroll_area.verticalScrollBar().setValue(self._v_start - delta.y())
        elif self._moved and self._pending_text_select_start is not None:
            if not self._selecting:
                self._selecting = True
                self._sel_start_idx = self._pending_text_select_start
                self._sel_end_idx = self._pending_text_select_start
            idx = self._word_index_at(QPointF(event.pos()))
            if idx is not None and idx != self._sel_end_idx:
                self._sel_end_idx = idx
                self.update()
            if self.is_scrollable():
                # 확대 상태에서 선택하며 화면 가장자리 밖으로 나가면 그쪽으로 조금씩 스크롤
                vp = self.scroll_area.viewport()
                p = vp.mapFromGlobal(event.globalPos())
                step = 24
                hb, vb = self.scroll_area.horizontalScrollBar(), self.scroll_area.verticalScrollBar()
                if p.x() < 0:
                    hb.setValue(hb.value() - step)
                elif p.x() > vp.width():
                    hb.setValue(hb.value() + step)
                if p.y() < 0:
                    vb.setValue(vb.value() - step)
                elif p.y() > vp.height():
                    vb.setValue(vb.value() + step)
        elif not self._dragging and self._press_pos is None:
            # 버튼을 안 누른 채 그냥 움직이는 중 — 링크 위에 있으면 손가락 커서로 안내
            if self._link_at(QPointF(event.pos())) is not None:
                self.setCursor(Qt.PointingHandCursor)
            else:
                self._cursor_over_word = self._word_under(QPointF(event.pos()))
                self.update_cursor()
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if self._region_mode and event.button() == Qt.LeftButton:
            box = self.region_pdf_rect()
            self._region_rect = None
            self.update()
            if box and self.on_region_done:
                self.on_region_done(box)
            return
        if self._dragging:
            self._dragging = False
            self.update_cursor()
        elif self._selecting:
            self._selecting = False
        elif not self._moved:
            # 드래그 없이 그냥 클릭 — 텍스트 선택 중이었다면 해제(일반 편집기와 같은 동작),
            # 그리고 Two/Wide 모드의 페이지 선택 콜백은 그대로 이어서 호출한다.
            if self.has_text_selection():
                self.clear_text_selection()
            if self._on_click and event.button() == Qt.LeftButton:
                ctrl_held = bool(event.modifiers() & Qt.ControlModifier)
                self._on_click(event.pos().x(), event.pos().y(), ctrl_held)
        self._press_pos = None
        self._pending_text_select_start = None
        super().mouseReleaseEvent(event)


class PageScrollArea(QScrollArea):
    """
    페이지를 표시하는 영역.
    - Ctrl+휠 = 줌
    - 확대된 상태에서 일반 휠 = 페이지 안에서 위아래 스크롤 (드래그 패닝도 가능)
    - 페이지 맞춤(줌아웃 최대) 상태에서 일반 휠 = 이전/다음 쪽 넘기기
    """

    def __init__(self, on_wheel_zoom, on_wheel_page, on_page_click=None):
        super().__init__()
        self._on_wheel_zoom = on_wheel_zoom
        self._on_wheel_page = on_wheel_page
        self.setWidgetResizable(False)
        self.setAlignment(Qt.AlignCenter)
        self.apply_theme()

        self.label = PannableLabel(self, on_click=on_page_click)
        self.setWidget(self.label)

    def apply_theme(self):
        self.setStyleSheet(f"QScrollArea {{ background-color: {THEME['bg2']}; border: none; }}" + qss_scrollbars(8))

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            # Ctrl+휠 = 줌
            self._on_wheel_zoom(1 if event.angleDelta().y() > 0 else -1)
            event.accept()
            return

        if self.label.is_scrollable():
            # 확대된 상태 → 페이지 내부 스크롤
            super().wheelEvent(event)
        else:
            # 페이지 맞춤 상태 → 휠로 쪽 넘기기 (위로 = 이전 쪽, 아래로 = 다음 쪽)
            self._on_wheel_page(1 if event.angleDelta().y() > 0 else -1)
            event.accept()

    def set_image(self, qimage: QImage):
        pixmap = QPixmap.fromImage(qimage)
        self.label.setPixmap(pixmap)
        self.label.resize(pixmap.size())
        self.label.update_cursor()

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key_PageUp, Qt.Key_PageDown):
            # QScrollArea가 기본적으로 이 키를 '자체 스크롤'로 가로채버려서,
            # (특히 다른 창을 오갔다 온 뒤 포커스가 이 영역에 있을 때) 쪽 넘기기가 먹통이 되는 문제 방지.
            # 여기서 소비하지 않고 무시(ignore)해서 상위인 메인 창의 keyPressEvent로 전달되게 한다.
            event.ignore()
            return
        super().keyPressEvent(event)


def dashed_box_icon(color, size: int = 16, dpr: float = 1.0) -> QIcon:
    """영역 가리기 모드 버튼에 쓰는 점선 네모 아이콘.
    기호 글자(□ 등)를 쓰면 Windows가 대체 글꼴을 찾느라 멈칫하므로 직접 그린다."""
    pm = QPixmap(int(size * dpr), int(size * dpr))
    pm.setDevicePixelRatio(dpr)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    pen = QPen(QColor(color), 1.6)
    pen.setStyle(Qt.DashLine)
    p.setPen(pen)
    p.setBrush(Qt.NoBrush)
    p.drawRect(QRectF(2.0, 3.0, size - 4.0, size - 7.0))
    p.end()
    return QIcon(pm)


def arrow_icon(direction: str, color, w: int, h: int, dpr: float = 1.0, chevron: bool = False, pad_left: int = 0) -> QIcon:
    """기호 문자(▾ ‹ › 등) 대신 쓰는 작은 화살표 그림. direction: 'down' / 'left' / 'right'.
    기본 글꼴(굴림)에 없는 기호를 쓰면 Windows가 대체 글꼴을 찾느라 설치된 글꼴 전체를 훑어
    처음 표시할 때 0.6초 넘게 멈추므로, 화면에 보이는 기호는 그림으로 그린다.
    chevron=True면 꺾쇠(선), 아니면 채운 삼각형."""
    pm = QPixmap(int((w + pad_left) * dpr), int(h * dpr))
    pm.setDevicePixelRatio(dpr)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.translate(pad_left, 0)           # 글자와 띄울 왼쪽 여백
    c = QColor(color)
    if direction == "down":
        pts = [QPointF(0.5, 1), QPointF(w - 0.5, 1), QPointF(w / 2, h - 1)]
    elif direction == "left":
        pts = [QPointF(w - 1.5, 1), QPointF(1.5, h / 2), QPointF(w - 1.5, h - 1)]
    else:
        pts = [QPointF(1.5, 1), QPointF(w - 1.5, h / 2), QPointF(1.5, h - 1)]
    if chevron:
        pen = QPen(c)
        pen.setWidthF(1.8)
        pen.setCapStyle(Qt.RoundCap)
        pen.setJoinStyle(Qt.RoundJoin)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        path = QPainterPath(pts[0])
        path.lineTo(pts[1])
        path.lineTo(pts[2])
        p.drawPath(path)
    else:
        p.setPen(Qt.NoPen)
        p.setBrush(c)
        p.drawPolygon(QPolygonF(pts))
    p.end()
    return QIcon(pm)


class _RowPadDelegate(QStyledItemDelegate):
    """목록 항목 위아래에 여백(px)을 더한다 — 스타일시트의 '::item { padding: Npx 0 }'과 같은 효과."""

    def __init__(self, pad, parent=None):
        super().__init__(parent)
        self._pad = pad

    def sizeHint(self, option, index):
        sz = super().sizeHint(option, index)
        return QSize(sz.width(), sz.height() + self._pad * 2)


class HintBubble(QWidget):
    """반투명 검은 둥근 상자에 굵은 흰 글씨 한 줄 (Wide 모드 진입 안내 등).
    크기는 글자 폭으로 직접 계산하고 글자도 직접 그린다 — QLabel의 크기 계산(sizeHint)이
    Windows 일부 PC에서 처음 한 번 1초 넘게 걸려 시작을 늦췄기 때문."""
    PAD_X, PAD_Y, RADIUS = 18, 8, 14

    def __init__(self, text: str, parent=None):
        super().__init__(parent)
        self.setAttribute(Qt.WA_TransparentForMouseEvents)
        f = QFont(self.font())
        f.setBold(True)
        self.setFont(f)
        self._text = ""
        self.setText(text)

    def setText(self, text: str):
        self._text = text
        fm = QFontMetrics(self.font())
        self.setFixedSize(fm.horizontalAdvance(text) + self.PAD_X * 2, fm.height() + self.PAD_Y * 2 + 3)
        self.update()

    def text(self):
        return self._text

    def paintEvent(self, e):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(0, 0, 0, 160))
        p.drawRoundedRect(QRectF(self.rect()), self.RADIUS, self.RADIUS)
        p.setPen(QColor("white"))
        p.setFont(self.font())
        fm = QFontMetrics(self.font())
        p.drawText(self.PAD_X, (self.height() - fm.height()) // 2 + fm.ascent(), self._text)   # 단순 그리기(기준선 위치 지정)
        p.end()


class BookmarkTree(QTreeWidget):
    """북마크 목록. 휠 이벤트를 이 목록 안에서만 처리하고, 절대 다른 위젯(페이지 뷰어)으로 새어나가지 않도록 한다."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        # 스타일시트 대신 팔레트·테두리 설정·항목 높이 위임자로 같은 모양을 낸다.
        # (Windows에서 이 목록에 setStyleSheet를 걸면 그 한 번에 0.7초 가까이 걸려 시작이 느려졌음)
        self.setFrameShape(QFrame.NoFrame)
        self.setItemDelegate(_RowPadDelegate(2, self))
        self.apply_theme()

    def apply_theme(self):
        # 옆의 페이지 뷰와 구분되도록 사이드 패널 색(panel2)을 쓴다 — 배경은 paintEvent에서 직접 칠함.
        # (팔레트로 지정하면 테마를 바꿀 때 앱 전체 스타일 재적용에 덮여 버린다. 글자색은 앱 팔레트를 따름)
        self.viewport().update()

    def paintEvent(self, event):
        p = QPainter(self.viewport())
        p.fillRect(event.rect(), QColor(THEME["panel2"]))
        p.end()
        super().paintEvent(event)

    def wheelEvent(self, event):
        super().wheelEvent(event)
        event.accept()  # 이 위젯이 항상 이벤트를 소비 — 페이지 뷰어의 휠 동작과 완전히 분리


class PageThumbnailWidget(QLabel):
    """페이지 썸네일 한 장을 보여주는 위젯.
    클릭(선택)과 드래그 시작을 감지해서 부모 ThumbnailPanel에 알리기만 하고,
    실제 선택 상태 관리·순서 변경은 ThumbnailPanel/PDFClickPrinter가 담당한다.

    생성 시점에는 실제 페이지를 렌더링하지 않고(비용이 큼), 크기만 정확한 회색
    플레이스홀더로 즉시 만들어둔다 — 이래야 수백 쪽짜리 문서를 열어도 그리드/스크롤
    영역이 바로 잡히면서 화면이 안 멈춘다. 실제 페이지 이미지는 스크롤해서 화면에
    보일 때(ensure_rendered) 그때 처음 한 번만 그린다."""

    THUMB_W = 130      # 기본 폭(페이지뷰 기본 너비에서의 크기)
    MIN_THUMB_W = 80   # 페이지뷰를 좁혔을 때의 최소 폭 — A4 기준 80x113px, 쪽 배치와 큰 글씨는 알아볼 수 있는 정도
    DRAG_THRESHOLD = 8

    def __init__(self, panel: "ThumbnailPanel", page_index: int):
        # 부모 없이 QLabel을 만들면 grid_layout에 addWidget으로 편입되기 전까지
        # 잠깐 "독립된 최상위 창"으로 취급돼, 화면 한가운데에 아주 짧게 깜빡이는 원인이 된다.
        # 처음부터 grid_host를 부모로 줘서 그런 일이 아예 생기지 않게 한다.
        super().__init__(panel.grid_host)
        self.panel = panel
        self.page_index = page_index
        self._selected = False
        self._press_pos = None
        self._dragging = False
        self._rendered = False
        self._src_pixmap = None  # 마지막으로 실제 렌더링한 원본(폭을 드래그하는 동안 이걸 늘이고 줄여서 보여줌)
        self.setAlignment(Qt.AlignCenter)
        self.setCursor(Qt.PointingHandCursor)
        self._build_placeholder()
        self.set_selected(False)

    def _canvas_size(self):
        """실제 렌더링 결과와 정확히 같은 크기를 페이지 렌더링 없이(rect만 읽어서) 계산."""
        doc = self.panel.win.doc
        page = doc[self.page_index]
        pw, ph = page.rect.width, page.rect.height
        if pw <= 0 or ph <= 0:
            return 100, 140
        scale = self.panel.thumb_w / pw
        return round(pw * scale) + 8, round(ph * scale) + 26

    def _build_placeholder(self):
        doc = self.panel.win.doc
        if not doc or self.page_index >= len(doc):
            return
        w, h = self._canvas_size()
        canvas = QPixmap(w, h)
        canvas.fill(Qt.transparent)
        painter = QPainter(canvas)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(QPen(QColor(THEME["page_border"]), 1))
        painter.setBrush(QColor(THEME["panel"]))  # 아직 안 그려진 페이지는 옅은 회색 사각형만
        painter.drawRect(4, 4, w - 9, h - 31)
        painter.setPen(QColor(THEME["dim"]))
        painter.drawText(QRectF(0, h - 20, w, 18), Qt.AlignCenter, f"{self.page_index + 1}")
        painter.end()
        self.setPixmap(canvas)
        self.setFixedSize(canvas.size())

    def ensure_rendered(self):
        """실제로 화면에 보이는(또는 보일 예정인) 썸네일만 이 시점에 처음으로 렌더링한다."""
        if self._rendered:
            return
        self._rendered = True
        self._render_thumb()

    def _render_thumb(self):
        doc = self.panel.win.doc
        if not doc or self.page_index >= len(doc):
            return
        page = doc[self.page_index]
        pw, ph = page.rect.width, page.rect.height
        if pw <= 0 or ph <= 0:
            return
        scale = self.panel.thumb_w / pw
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale))
        img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
        qpix = QPixmap.fromImage(img)

        # 페이지 이미지 + 아래쪽 쪽 번호 라벨을 하나의 캔버스에 합성
        canvas = QPixmap(qpix.width() + 8, qpix.height() + 26)
        canvas.fill(Qt.transparent)
        painter = QPainter(canvas)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(QPen(QColor(THEME["page_border"]), 1))
        painter.setBrush(QColor("white"))
        painter.drawRect(4, 4, qpix.width() - 1, qpix.height() - 1)
        painter.drawPixmap(4, 4, qpix)
        painter.setPen(QColor(THEME["dim"]))
        painter.drawText(
            QRectF(0, qpix.height() + 6, canvas.width(), 18),
            Qt.AlignCenter, f"{self.page_index + 1}"
        )
        painter.end()
        self._src_pixmap = canvas
        self.setPixmap(canvas)
        self.setFixedSize(canvas.size())

    def preview_scale(self):
        """페이지뷰 폭을 드래그하는 동안: 다시 렌더링하지 않고 이미 그린 이미지를 새 크기로 늘이거나 줄여서 바로 보여준다."""
        w, h = self._canvas_size()
        if self._src_pixmap is not None:
            self.setPixmap(self._src_pixmap.scaled(w, h, Qt.IgnoreAspectRatio, Qt.SmoothTransformation))
            self.setFixedSize(w, h)
        else:
            self._build_placeholder()  # 아직 안 그린 칸은 새 크기의 회색 칸으로

    def set_selected(self, selected: bool):
        self._selected = selected
        if selected:
            self.setStyleSheet(
                f"border: 3px solid {THEME['sel']}; border-radius: 8px; background-color: {THEME['selBg']};"
            )
        else:
            self.setStyleSheet("border: 3px solid transparent; border-radius: 8px;")

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._press_pos = event.pos()
            self._dragging = False
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._press_pos is not None and not self._dragging:
            if (event.pos() - self._press_pos).manhattanLength() > self.DRAG_THRESHOLD:
                self._dragging = True
                self.panel.begin_drag(self.page_index)
        if self._dragging:
            self.panel.update_drag_indicator(event.globalPos())
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        ctrl_held = bool(event.modifiers() & Qt.ControlModifier)
        shift_held = bool(event.modifiers() & Qt.ShiftModifier)
        if self._dragging:
            moved = self.panel.finish_drag()
            if not moved:
                # 살짝 움직여서 드래그로 인식됐지만 실제로는 제자리에 놓인 경우(=사실상 그냥 클릭이었던 것)
                # — 스크롤해서 멀리 있는 썸네일을 클릭할 때 미세하게 흔들리는 경우가 특히 그렇다.
                # 이때 그냥 무시하지 않고 일반 클릭(선택 + 문서뷰 이동)으로 처리한다.
                self.panel.handle_thumb_clicked(self.page_index, ctrl_held, shift_held)
        elif self._press_pos is not None and event.button() == Qt.LeftButton:
            self.panel.handle_thumb_clicked(self.page_index, ctrl_held, shift_held)
        self._press_pos = None
        self._dragging = False
        super().mouseReleaseEvent(event)

    def contextMenuEvent(self, event):
        # 이미 선택돼 있는(여러 장 포함) 썸네일 위에서 우클릭하면 선택을 유지,
        # 선택 밖의 썸네일이면 그 한 장만 새로 선택한 뒤 메뉴를 띄운다.
        if self.page_index not in self.panel.win.selected_pages:
            self.panel.handle_thumb_clicked(self.page_index, ctrl_held=False, shift_held=False)
        self.panel.show_context_menu(event.globalPos())


class ThumbnailPanel(QWidget):
    """왼쪽 패널의 [페이지] 탭에서 보이는 페이지 썸네일 그리드.
    - 클릭: 문서 뷰의 페이지 선택과 같은 개념으로 단일/Ctrl 다중/Shift 범위 선택
    - 드래그: 선택된 썸네일을 다른 위치로 끌어다 놓으면 실제 페이지 순서가 바뀜
      (썸네일 사이에 파란색 삽입 표시선이 실시간으로 나타남)
    실제 문서(win.doc)와 선택 상태(win.selected_pages)는 PDFClickPrinter가 그대로 갖고 있고,
    이 패널은 그것을 그리고 조작하는 뷰 역할만 한다."""

    GRID_MARGIN = 10   # grid_layout의 좌우 여백 (한쪽당)
    GRID_SPACING = 10  # 썸네일 사이 간격
    SCROLLBAR_BUFFER = 22  # 세로 스크롤바 + 약간의 여유

    @staticmethod
    def preferred_width(columns: int = 2) -> int:
        """썸네일이 잘리지 않고 한 줄에 columns개가 들어갈 최소 폭을 계산."""
        cell_w = PageThumbnailWidget.THUMB_W + 8  # _render_thumb에서 캔버스에 +8 여백을 주므로
        return (
            ThumbnailPanel.GRID_MARGIN * 2
            + ThumbnailPanel.GRID_SPACING * (columns - 1)
            + cell_w * columns
            + ThumbnailPanel.SCROLLBAR_BUFFER
        )

    def __init__(self, win):
        super().__init__()
        self.win = win
        self.columns = 2  # 기본값: 한 줄에 2매씩 미리보기
        self.thumb_w = PageThumbnailWidget.THUMB_W  # 현재 썸네일 폭(px) — 패널 폭에 맞춰 커지고 작아진다
        self._sharp_w = self.thumb_w  # 썸네일이 실제로(선명하게) 렌더링된 기준 폭
        self._row_tops = []     # 줄별 윗좌표 (세로형/가로형 혼재 문서는 줄 높이가 제각각)
        self._row_heights = []
        self._resize_thumb_timer = QTimer(self)
        self._resize_thumb_timer.setSingleShot(True)
        self._resize_thumb_timer.setInterval(120)
        self._resize_thumb_timer.timeout.connect(self._apply_thumb_width)
        self._thumb_widgets = []
        self._drag_source_indices = None
        self._insert_indicator_index = None
        self._last_shift_anchor = None
        self._build_generation = 0  # 문서를 새로 열거나 다시 rebuild할 때마다 증가시켜, 오래된 예약 작업을 무시하기 위한 값
        self._pending_build_index = 0
        # 썸네일을 드래그하는 동안 마우스가 패널 위/아래 가장자리에 닿아 있으면 자동으로 스크롤시키는 타이머.
        # (마우스를 가만히 두면 mouseMove 이벤트가 오지 않으므로, 이벤트가 아니라 타이머로 위치를 계속 확인한다)
        self._autoscroll_timer = QTimer(self)
        self._autoscroll_timer.setInterval(30)
        self._autoscroll_timer.timeout.connect(self._on_autoscroll_timer)
        self._page_offset = 1  # rebuild()에서 문서 쪽수에 따라 0(2쪽 이하) 또는 1(3쪽 이상)로 다시 정해짐

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        outer.addWidget(self.scroll)

        self.grid_host = QWidget()
        self.grid_layout = QGridLayout(self.grid_host)
        self.grid_layout.setContentsMargins(10, 10, 10, 10)
        self.grid_layout.setSpacing(10)
        self.scroll.setWidget(self.grid_host)

        # 드래그 중 삽입 위치를 보여주는 파란 형광색 표시선 (grid_host 위에 떠 있음)
        self.insert_line = QWidget(self.grid_host)
        self.insert_line.hide()
        self.apply_theme()

        # 스크롤하거나 창 크기가 바뀔 때마다, 그 시점에 화면에 보이는 썸네일만 실제로 렌더링한다.
        self.scroll.verticalScrollBar().valueChanged.connect(lambda _: self.render_visible_thumbnails())

        # 다른 PDF 파일을 이 페이지뷰 위로 드래그해서 특정 위치에 끼워넣을 수 있도록.
        # (자식 위젯인 scroll/grid_host/각 썸네일은 acceptDrops를 켜지 않았기 때문에,
        # Qt가 자동으로 이 ThumbnailPanel까지 이벤트를 올려보내준다 — 그 바깥(문서 뷰 등)에
        # 놓으면 지금처럼 메인 윈도우가 받아서 "문서 전체 교체"로 처리된다.)
        self.setAcceptDrops(True)

    MAX_THUMB_W = 420

    def apply_theme(self):
        """테마가 바뀌었을 때: 배경·삽입선 색을 바꾸고, 이미 그려둔 썸네일은 새 색으로 다시 그린다."""
        T = THEME
        self.scroll.setStyleSheet(f"QScrollArea {{ border: none; background-color: {T['panel2']}; }}" + qss_scrollbars(8))
        self.grid_host.setStyleSheet(f"background-color: {T['panel2']};")
        self.insert_line.setStyleSheet(f"background-color: {T['sel']}; border-radius: 1px;")
        for t in self._thumb_widgets:
            t._rendered = False
            t._src_pixmap = None
            t._build_placeholder()
            t.set_selected(t._selected)
        self.render_visible_thumbnails()

    def _wanted_thumb_w(self) -> int:
        """지금 패널 폭에서 한 줄에 columns개가 꼭 맞게 들어가는 썸네일 폭 (MIN_THUMB_W ~ MAX_THUMB_W)."""
        avail = (self.width() - self.GRID_MARGIN * 2 - self.GRID_SPACING * (self.columns - 1)
                 - self.SCROLLBAR_BUFFER)
        w = avail // self.columns - 8
        return max(PageThumbnailWidget.MIN_THUMB_W, min(self.MAX_THUMB_W, w))

    def _top_row(self) -> int:
        return self._row_of_y(self.scroll.verticalScrollBar().value())

    def _restore_top_row(self, row: int):
        if self._row_tops:
            row = max(0, min(row, len(self._row_tops) - 1))
            self.scroll.verticalScrollBar().setValue(self._row_tops[row] - self.GRID_MARGIN)

    def _live_resize_thumbs(self, new_w: int):
        """폭을 드래그하는 동안(실시간): 화면에 보이는 썸네일은 이미 그린 이미지를 늘이거나 줄여 보여주고,
        나머지는 칸 크기만 맞춘다. 다시 렌더링하지 않으므로 가볍다. 선명한 렌더링은 멈춘 뒤 _apply_thumb_width에서."""
        top_row = self._top_row()
        self.thumb_w = new_w
        first, last = self._visible_index_range()
        for i, t in enumerate(self._thumb_widgets):
            if first <= i <= last:
                t.preview_scale()
            else:
                t.setFixedSize(*t._canvas_size())
        self._recompute_rows()
        self._restore_top_row(top_row)

    def _apply_thumb_width(self):
        """폭 드래그가 멈췄을 때: 새 크기로 선명하게 다시 그린다 (보이는 것만, 나머지는 스크롤할 때)."""
        if self._sharp_w == self.thumb_w:
            return
        top_row = self._top_row()
        self._sharp_w = self.thumb_w
        for t in self._thumb_widgets:
            t._rendered = False
            t._src_pixmap = None
            t.setFixedSize(*t._canvas_size())
        self._recompute_rows()
        self._restore_top_row(top_row)
        first, last = self._visible_index_range()
        for i, t in enumerate(self._thumb_widgets):
            if not (first <= i <= last):
                t._build_placeholder()  # 화면 밖은 가벼운 회색 칸으로 (보일 때 렌더링)
        self.render_visible_thumbnails()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        new_w = self._wanted_thumb_w()
        if new_w != self.thumb_w:
            self._live_resize_thumbs(new_w)
        if self.thumb_w != self._sharp_w:
            self._resize_thumb_timer.start()  # 드래그를 멈추고 잠시 뒤 선명하게 다시 그림
        else:
            self.render_visible_thumbnails()

    def dragEnterEvent(self, event):
        urls = event.mimeData().urls() if event.mimeData().hasUrls() else []
        if self.win.doc and any(u.toLocalFile().lower().endswith(".pdf") or is_hwp_path(u.toLocalFile())
                                or is_image_path(u.toLocalFile())
                                for u in urls):
            event.acceptProposedAction()

    def dragMoveEvent(self, event):
        if not self.win.doc:
            event.ignore()
            return
        local = self.grid_host.mapFromGlobal(self.mapToGlobal(event.pos()))
        self._show_insert_line(self._nearest_gap_index(local))
        event.acceptProposedAction()

    def dragLeaveEvent(self, event):
        self.insert_line.hide()

    def dropEvent(self, event):
        self.insert_line.hide()
        if not self.win.doc:
            event.ignore()
            return
        urls = [u.toLocalFile() for u in event.mimeData().urls()]
        hwp_paths = sorted((p for p in urls if is_hwp_path(p)), key=lambda p: os.path.basename(p).lower())
        img_paths = sorted((p for p in urls if is_image_path(p)), key=lambda p: os.path.basename(p).lower())
        path = None
        for p in urls:
            if p.lower().endswith(".pdf"):
                path = p
                break
        if not path and not hwp_paths and not img_paths:
            event.ignore()
            return
        local = self.grid_host.mapFromGlobal(self.mapToGlobal(event.pos()))
        insert_at = self._nearest_gap_index(local)  # _thumb_widgets 순서 = 문서 페이지 순서라 그대로 삽입 위치로 씀
        event.acceptProposedAction()
        if hwp_paths:  # 한글 파일: PDF로 변환한 뒤 같은 방식으로 끼워넣는다
            self.win.insert_hwp_files(hwp_paths, insert_at)
        elif img_paths:  # 그림 파일: A4 한 장씩으로 만들어 끼워넣는다
            self.win.insert_images(img_paths, insert_at)
        else:
            self.win.insert_external_pdf(path, insert_at)

    def _clear_widgets(self):
        for w in self._thumb_widgets:
            w.setParent(None)
            w.deleteLater()
        self._thumb_widgets = []
        while self.grid_layout.count():
            self.grid_layout.takeAt(0)

    def rebuild(self):
        """문서 전체를 기준으로 썸네일 위젯을 처음부터 다시 만든다.
        (페이지 순서 변경/복사/붙여넣기/잘라내기 이후 호출됨)

        각 썸네일은 처음엔 크기만 맞는 가벼운 회색 플레이스홀더로 만들고(페이지를
        실제로 렌더링하지 않아 아주 빠름), 실제 페이지 이미지는 스크롤해서 화면에
        보이는 것만 그때그때 그린다 — 그래서 900쪽짜리 문서를 열어도 시작할 때
        900장을 전부 렌더링하느라 멈추는 일이 없다."""
        self._clear_widgets()
        self._build_generation += 1
        my_generation = self._build_generation
        self._pending_build_index = 0
        self._row_tops = []
        self._row_heights = []

        if not self.win.doc:
            return

        # TWO 모드와 같은 규칙: 문서가 2쪽 이하면 1쪽부터 나란히, 3쪽 이상이면
        # 책을 펼친 모양처럼 1쪽 앞에 한 칸을 비우고 오른쪽부터 시작한다.
        self._page_offset = 1 if len(self.win.doc) >= 3 else 0

        self._build_next_batch(my_generation)

    def _build_next_batch(self, generation: int, batch_size: int = 200):
        # 그 사이 문서가 바뀌었거나 새 rebuild가 시작됐으면, 이 예전 작업은 조용히 멈춘다.
        if generation != self._build_generation or not self.win.doc:
            return
        doc = self.win.doc
        total = len(doc)
        end = min(self._pending_build_index + batch_size, total)
        for idx in range(self._pending_build_index, end):
            thumb = PageThumbnailWidget(self, idx)  # 이 시점엔 플레이스홀더만 생성 (가벼움)
            self._thumb_widgets.append(thumb)
            # TWO 모드와 같은 규칙(rebuild에서 정한 _page_offset)에 따라 배치
            row, col = divmod(idx + self._page_offset, self.columns)
            self.grid_layout.addWidget(thumb, row, col)
        self._pending_build_index = end
        self._recompute_rows()
        self.sync_selection()
        self.render_visible_thumbnails()  # 지금까지 만들어진 것 중 화면에 보이는 건 바로 렌더링

        if self._pending_build_index < total:
            QTimer.singleShot(0, lambda: self._build_next_batch(generation, batch_size))

    def _recompute_rows(self):
        """줄마다 높이가 다를 수 있다(세로형/가로형이 섞인 문서). 그래서 '셀 하나 크기 x 줄 수'로
        위치를 어림하지 않고, 줄별 실제 높이(그 줄 썸네일 중 가장 큰 높이)로 각 줄의 윗좌표를 미리 계산해 둔다.
        (플레이스홀더도 실제 렌더링과 같은 크기라 렌더링 전에도 정확하다.)"""
        n = len(self._thumb_widgets)
        cols = self.columns
        rows = (n + self._page_offset + cols - 1) // cols if n else 0
        heights = [0] * rows
        for i, t in enumerate(self._thumb_widgets):
            r = (i + self._page_offset) // cols
            heights[r] = max(heights[r], t.height())
        if rows and self._page_offset:
            heights[0] = max(heights[0], self._thumb_widgets[0].height())  # 첫 줄의 빈 칸도 같은 높이
        tops = []
        y = self.GRID_MARGIN
        for h in heights:
            tops.append(y)
            y += h + self.GRID_SPACING
        self._row_heights = heights
        self._row_tops = tops

    def _row_of_y(self, y: float) -> int:
        """스크롤 좌표 y가 속한 줄 번호."""
        import bisect
        if not self._row_tops:
            return 0
        return max(0, min(len(self._row_tops) - 1, bisect.bisect_right(self._row_tops, y) - 1))

    def render_visible_thumbnails(self):
        """지금 스크롤 위치(와 위아래 약간의 여유 범위)에 들어오는 썸네일만 실제로 렌더링한다.

        widget.geometry()는 Qt가 실제로 레이아웃 계산을 한 번 마쳐야만 정확해지는데, 위젯을
        막 추가한 직후엔 이 계산이 아직 안 끝나 있을 수 있어서(특히 대량으로 한꺼번에 추가할
        때) geometry() 기반 판정이 타이밍에 따라 틀릴 위험이 있다. 대신 이미 setFixedSize로
        확정된 셀 크기와, 우리가 직접 정한 배치 규칙(문서가 3쪽 이상이면 1쪽 앞에 한 칸을
        비우는 TWO 모드식 오프셋 + columns열 그리드)
        을 이용해 "몇 번째 줄이 지금 화면에 보이는가"를 순수 계산으로 구해서, 그 줄에 속한
        페이지 인덱스만 렌더링한다. 레이아웃 타이밍에 전혀 의존하지 않아 더 안정적이다."""
        if not self._thumb_widgets:
            return
        first_idx, last_idx = self._visible_index_range()
        for idx in range(first_idx, last_idx + 1):
            thumb = self._thumb_widgets[idx]
            if not thumb._rendered:
                thumb.ensure_rendered()

    def _visible_index_range(self, margin: int = 500):
        """지금 스크롤 위치(위아래 margin px 여유 포함)에 들어오는 페이지 인덱스 범위 (first, last).
        줄 높이가 제각각일 수 있어(가로/세로 혼재) 줄별 윗좌표 표(_row_tops)로 판정한다."""
        if not self._thumb_widgets or not self._row_tops:
            return 0, -1
        scrollbar = self.scroll.verticalScrollBar()
        viewport_h = self.scroll.viewport().height()
        # margin: 스크롤 중 빈 회색 박스가 잠깐 보이는 걸 줄이기 위해 위아래로 미리 렌더링해두는 범위
        first_row = self._row_of_y(scrollbar.value() - margin)
        last_row = self._row_of_y(scrollbar.value() + viewport_h + margin)
        total = len(self._thumb_widgets)
        offset = self._page_offset
        first_idx = max(0, first_row * self.columns - offset)
        last_idx = min(total - 1, (last_row + 1) * self.columns - 1 - offset)
        return first_idx, last_idx

    def sync_selection(self):
        for thumb in self._thumb_widgets:
            thumb.set_selected(thumb.page_index in self.win.selected_pages)

    # ---------- 클릭 선택 ----------
    def handle_thumb_clicked(self, page_index: int, ctrl_held: bool, shift_held: bool):
        if shift_held and self._last_shift_anchor is not None:
            lo, hi = sorted((self._last_shift_anchor, page_index))
            self.win.selected_pages = set(range(lo, hi + 1))
        elif ctrl_held:
            if page_index in self.win.selected_pages:
                self.win.selected_pages.discard(page_index)
            else:
                self.win.selected_pages.add(page_index)
            self._last_shift_anchor = page_index
        else:
            if self.win.selected_pages == {page_index}:
                self.win.selected_pages = set()  # 단독 선택된 페이지를 다시 클릭 -> 전체 해제
            else:
                self.win.selected_pages = {page_index}
            self._last_shift_anchor = page_index

        self.win.current_page = page_index
        self.win._kb_target = "thumb"  # 이후 방향키는 페이지뷰 선택 이동으로 쓴다
        self.sync_selection()
        # Single: 그 페이지로 이동 / Two: 그 페이지가 속한 스프레드로 이동(좌우 위치도 자동으로 맞음)
        # / Wide: 그 페이지가 속한 고정 묶음으로 이동 — 선택 상태(selected_pages)는 그대로 유지됨
        self.win._sync_document_view_to(page_index)

    def move_selection(self, d_row: int, d_col: int) -> bool:
        """한 장만 선택된 상태에서 방향키로 선택을 옮긴다. 옮긴 썸네일이 화면 밖이면 그만큼 스크롤.
        옮길 곳이 없으면(문서 끝/처음) 선택은 그대로 두고 False."""
        if len(self.win.selected_pages) != 1 or not self._thumb_widgets:
            return False
        cur = next(iter(self.win.selected_pages))
        cols = self.columns
        row, col = divmod(cur + self._page_offset, cols)
        new_row, new_col = row + d_row, col + d_col
        if not (0 <= new_col < cols):
            new_idx = cur + d_col  # 줄 끝에서 좌/우: 다음(이전) 줄로 이어서
        else:
            new_idx = new_row * cols + new_col - self._page_offset
        total = len(self._thumb_widgets)
        if new_idx < 0 or new_idx >= total:
            # 위/아래로 더 갈 곳이 없어도, 아직 화면 밖에 걸친 줄이 있으면 스크롤은 해준다
            self._scroll_to_page(cur)
            return True
        self.win.selected_pages = {new_idx}
        self._last_shift_anchor = new_idx
        self.win.current_page = new_idx
        self.sync_selection()
        self._scroll_to_page(new_idx)
        self.win._sync_document_view_to(new_idx)
        return True

    def center_on_page(self, page_index: int):
        """문서 뷰에서 페이지를 선택했을 때: 페이지뷰를 스크롤해 그 썸네일이 세로 가운데 오도록 한다."""
        if not (0 <= page_index < len(self._thumb_widgets)):
            return
        if not self._row_tops:
            return
        row = (page_index + self._page_offset) // self.columns
        top, cell_h = self._row_tops[row], self._row_heights[row]
        bar = self.scroll.verticalScrollBar()
        bar.setValue(int(top + cell_h / 2 - self.scroll.viewport().height() / 2))
        self.render_visible_thumbnails()

    def _scroll_to_page(self, page_index: int):
        if not self._row_tops:
            return
        row = (page_index + self._page_offset) // self.columns
        top = self._row_tops[row]
        bottom = top + self._row_heights[row]
        bar = self.scroll.verticalScrollBar()
        view_h = self.scroll.viewport().height()
        if top < bar.value():
            bar.setValue(top - self.GRID_MARGIN)
        elif bottom > bar.value() + view_h:
            bar.setValue(bottom - view_h + self.GRID_MARGIN)
        self.render_visible_thumbnails()

    # ---------- 우클릭 메뉴 ----------
    def show_context_menu(self, global_pos):
        win = self.win
        has_selection = bool(win.selected_pages)
        has_clipboard = win._page_clipboard is not None and len(win._page_clipboard) > 0

        menu = QMenu(self)
        copy_action = menu.addAction("복사")
        cut_action = menu.addAction("잘라내기")
        paste_action = menu.addAction("붙여넣기")
        menu.addSeparator()
        add_blank_action = menu.addAction("빈 페이지 추가")
        menu.addSeparator()
        delete_action = menu.addAction("삭제")

        copy_action.setEnabled(has_selection)
        cut_action.setEnabled(has_selection)
        paste_action.setEnabled(has_clipboard)
        add_blank_action.setEnabled(has_selection)
        delete_action.setEnabled(has_selection)

        chosen = menu.exec_(global_pos)
        if chosen is copy_action:
            win.copy_selected_pages()
        elif chosen is cut_action:
            win.cut_selected_pages()
        elif chosen is paste_action:
            win.paste_pages()
        elif chosen is add_blank_action:
            after_index = max(win.selected_pages) if win.selected_pages else win.current_page
            win.insert_blank_page(after_index)
        elif chosen is delete_action:
            win.delete_selected_pages()

    # ---------- 드래그로 순서 변경 ----------
    def begin_drag(self, page_index: int):
        if page_index not in self.win.selected_pages:
            self.win.selected_pages = {page_index}
            self.sync_selection()
        self._drag_source_indices = sorted(self.win.selected_pages)
        QApplication.setOverrideCursor(Qt.ClosedHandCursor)
        self._autoscroll_timer.start()

    def update_drag_indicator(self, global_pos: QPoint):
        local = self.grid_host.mapFromGlobal(global_pos)
        insert_index = self._nearest_gap_index(local)
        self._show_insert_line(insert_index)

    # 가장자리에서 이 거리(px) 안쪽으로 들어오면 스크롤이 시작되고, 가장자리에 가까울수록 빨라진다
    AUTOSCROLL_ZONE = 48
    AUTOSCROLL_MIN_STEP = 4        # 존 진입 직후의 느린 속도 (타이머 한 번당 px)
    AUTOSCROLL_MAX_STEP = 40       # 가장자리 끝에서의 속도
    AUTOSCROLL_OUTSIDE_BONUS = 30  # 패널 밖(위/아래)으로 벗어나면 더해지는 최대 추가 속도

    def _autoscroll_step(self, global_pos: QPoint) -> int:
        """드래그 중 마우스 위치(global_pos)에 따라 이번 틱에 스크롤할 양(px, 위로는 음수)을 계산해
        실제로 스크롤하고, 실제로 움직인 양을 돌려준다. 스크롤이 필요 없는 위치면 0."""
        viewport = self.scroll.viewport()
        local = viewport.mapFromGlobal(global_pos)
        zone = min(self.AUTOSCROLL_ZONE, max(1, viewport.height() // 3))
        # 좌우로 한참 벗어난 곳(예: 반대쪽 문서 화면)에 있을 때는 건드리지 않는다
        if local.x() < -80 or local.x() > viewport.width() + 80:
            return 0
        if local.y() < zone:
            depth = zone - local.y()           # 가장자리에 가까울수록 / 밖으로 나갈수록 커짐
            direction = -1
        elif local.y() > viewport.height() - zone:
            depth = local.y() - (viewport.height() - zone)
            direction = 1
        else:
            return 0
        ratio = min(depth, zone) / zone
        step = self.AUTOSCROLL_MIN_STEP + ratio * (self.AUTOSCROLL_MAX_STEP - self.AUTOSCROLL_MIN_STEP)
        if depth > zone:  # 패널 경계 바깥으로 벗어난 만큼 더 빠르게
            step += min(depth - zone, 120) / 120 * self.AUTOSCROLL_OUTSIDE_BONUS
        delta = direction * max(1, int(step))
        bar = self.scroll.verticalScrollBar()
        before = bar.value()
        bar.setValue(before + delta)
        moved = bar.value() - before
        if moved:
            # 스크롤로 썸네일들이 마우스 아래에서 움직였으니 삽입선 위치도 다시 계산
            self.update_drag_indicator(global_pos)
        return moved

    def _on_autoscroll_timer(self):
        # 드래그가 끝났거나(취소/재구성 포함) 마우스 왼쪽 버튼을 이미 뗀 상태면 타이머를 멈춘다
        if self._drag_source_indices is None or not (QApplication.mouseButtons() & Qt.LeftButton):
            self._autoscroll_timer.stop()
            return
        self._autoscroll_step(QCursor.pos())

    def _nearest_gap_index(self, local_pos: QPoint) -> int:
        if not self._thumb_widgets:
            return 0
        best_index = len(self._thumb_widgets)
        best_dist = None
        for i, thumb in enumerate(self._thumb_widgets):
            geo = thumb.geometry()
            if not (geo.top() <= local_pos.y() <= geo.bottom()):
                continue
            center_x = geo.center().x()
            if local_pos.x() < center_x:
                gap_index, dist = i, abs(local_pos.x() - geo.left())
            else:
                gap_index, dist = i + 1, abs(local_pos.x() - geo.right())
            if best_dist is None or dist < best_dist:
                best_dist = dist
                best_index = gap_index
        if best_dist is None:
            # 어느 행에도 y좌표가 걸리지 않으면(위/아래 빈 여백), 가장 가까운 행을 기준으로 판단
            best_row_dist = None
            for i, thumb in enumerate(self._thumb_widgets):
                geo = thumb.geometry()
                d = abs(local_pos.y() - geo.center().y())
                if best_row_dist is None or d < best_row_dist:
                    best_row_dist = d
                    best_index = i if local_pos.x() < geo.center().x() else i + 1
        return best_index

    def _show_insert_line(self, insert_index: int):
        self._insert_indicator_index = insert_index
        if insert_index < len(self._thumb_widgets):
            geo = self._thumb_widgets[insert_index].geometry()
            x, y, h = geo.left() - 7, geo.top() - 4, geo.height() + 8
        elif self._thumb_widgets:
            geo = self._thumb_widgets[-1].geometry()
            x, y, h = geo.right() + 4, geo.top() - 4, geo.height() + 8
        else:
            x, y, h = 10, 10, 40
        self.insert_line.setGeometry(x, y, 4, h)
        self.insert_line.show()
        self.insert_line.raise_()

    def finish_drag(self) -> bool:
        """실제로 페이지 순서가 바뀌었으면 True, 제자리에 놓여서 아무 변화가 없었으면 False를 반환."""
        self._autoscroll_timer.stop()
        QApplication.restoreOverrideCursor()
        self.insert_line.hide()
        indices = self._drag_source_indices
        insert_before = self._insert_indicator_index
        self._drag_source_indices = None
        self._insert_indicator_index = None
        if indices is None or insert_before is None:
            return False
        if min(indices) <= insert_before <= max(indices) + 1:
            return False  # 원래 위치와 실질적으로 같은 자리에 놓은 경우 -> 변화 없음
        new_pos = self.win.move_pages(indices, insert_before)
        self.win.selected_pages = set(range(new_pos, new_pos + len(indices)))
        self.win.refresh_after_edit()
        return True


class EnterSafeLineEdit(QLineEdit):
    """Enter를 누르면 그 자리에서 이동/검색 등 원하는 동작만 하고, 인쇄 단축키(Enter)로
    이벤트가 새어나가지 않도록 확실히 소비하는 입력칸. 페이지 번호 입력칸과 검색창에서 씀."""

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key_Return, Qt.Key_Enter):
            self.returnPressed.emit()
            event.accept()
            return
        super().keyPressEvent(event)


def _format_page_number(fmt: str, page_num: int, total: int) -> str:
    """페이지 번호 표시 서식. fmt: 'number'(1) / 'number_total'(1 / n) / 'dash'(- 1 -)."""
    if fmt == "number_total":
        return f"{page_num} / {total}"
    if fmt == "dash":
        return f"- {page_num} -"
    return str(page_num)


def _draw_page_number_overlay(
    painter, page_rect: QRect, text: str, position: str,
    font_family: str, font_size_pt: float, margin_pt: float, px_per_pt: float,
):
    """실제로 그려진 페이지 이미지 영역(page_rect) 기준으로 페이지 번호를 얹어 그린다.
    원본 PDF는 전혀 건드리지 않고, 인쇄(또는 미리보기) 시점에만 덧씌우는 방식이라
    실사용해보고 마음에 안 들면 언제든 껐다 켤 수 있고, 원본 파일은 항상 그대로 남는다.

    font_size_pt/margin_pt는 실제 인쇄 크기 기준의 "포인트(pt)" 값이고, px_per_pt는
    지금 이 page_rect가 실제 페이지의 1pt를 몇 픽셀로 그리고 있는지의 비율이다.
    이 비율을 곱해서 픽셀 크기를 정하기 때문에, 실제 인쇄든 축소된 미리보기든
    항상 같은 비례로(예: 진짜 인쇄될 때와 같은 위치/크기 느낌으로) 보인다."""
    painter.save()
    font = QFont(font_family)
    px_size = max(6, round(font_size_pt * px_per_pt))
    font.setPixelSize(px_size)
    painter.setFont(font)
    metrics = painter.fontMetrics()
    text_w = metrics.horizontalAdvance(text)
    text_h = metrics.height()
    margin_px = max(1, round(margin_pt * px_per_pt))

    y = (page_rect.bottom() - margin_px - text_h) if "bottom" in position else (page_rect.top() + margin_px)
    if position.endswith("center"):
        x = page_rect.center().x() - text_w // 2
    elif position.endswith("right"):
        x = page_rect.right() - margin_px - text_w
    else:  # left
        x = page_rect.left() + margin_px

    painter.setPen(QColor(70, 70, 70))
    painter.drawText(QRect(x, y, text_w + 4, text_h), Qt.AlignLeft | Qt.AlignVCenter, text)
    painter.restore()


# ======================================================================
#  프린터 드라이버 자체 설정 화면 (Windows 전용, 추가 설치 없이 ctypes로 호출)
# ======================================================================
# DEVMODEW 구조체에서 쓰는 위치(바이트 오프셋)와 dmFields 비트
_DM_OFF = {"fields": 72, "orientation": 76, "paper": 78, "length": 80, "width": 82,
           "source": 88, "color": 92, "duplex": 94}
_DMF_ORIENTATION, _DMF_PAPERSIZE, _DMF_DEFAULTSOURCE = 0x1, 0x2, 0x200
_DMF_COLOR, _DMF_DUPLEX = 0x800, 0x1000


def show_driver_properties(printer_name: str, hwnd: int, devmode_in: bytes = None):
    """프린터 드라이버가 제공하는 자체 설정 화면('인쇄 기본 설정')을 바로 띄운다.
    확인을 누르면 설정이 담긴 DEVMODE(bytes)를, 취소하면 None을 반환한다.
    devmode_in이 있으면 그 값을 초기값으로 보여준다(이전에 정한 설정 이어서 편집).
    Windows가 아니거나 호출에 실패하면 예외를 던진다."""
    import ctypes
    from ctypes import wintypes
    if sys.platform != "win32":
        raise OSError("Windows에서만 사용할 수 있습니다.")
    DM_OUT_BUFFER, DM_IN_BUFFER, DM_IN_PROMPT, IDOK = 2, 8, 4, 1
    winspool = ctypes.WinDLL("winspool.drv", use_last_error=True)
    winspool.OpenPrinterW.argtypes = [wintypes.LPWSTR, ctypes.POINTER(wintypes.HANDLE), ctypes.c_void_p]
    winspool.OpenPrinterW.restype = wintypes.BOOL
    winspool.ClosePrinter.argtypes = [wintypes.HANDLE]
    winspool.DocumentPropertiesW.argtypes = [
        wintypes.HWND, wintypes.HANDLE, wintypes.LPWSTR, ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD]
    winspool.DocumentPropertiesW.restype = ctypes.c_long
    handle = wintypes.HANDLE()
    if not winspool.OpenPrinterW(printer_name, ctypes.byref(handle), None):
        raise OSError(f"프린터를 열 수 없습니다: {printer_name}")
    try:
        size = winspool.DocumentPropertiesW(hwnd, handle, printer_name, None, None, 0)
        if size <= 0:
            raise OSError("프린터 설정 정보를 가져오지 못했습니다.")
        buf_in = ctypes.create_string_buffer(size)
        if devmode_in and len(devmode_in) == size:
            ctypes.memmove(buf_in, devmode_in, size)
        else:  # 처음이면 이 프린터의 기본 설정에서 시작
            if winspool.DocumentPropertiesW(hwnd, handle, printer_name, buf_in, None, DM_OUT_BUFFER) != IDOK:
                raise OSError("프린터 기본 설정을 가져오지 못했습니다.")
        buf_out = ctypes.create_string_buffer(size)
        res = winspool.DocumentPropertiesW(
            hwnd, handle, printer_name, buf_out, buf_in, DM_IN_BUFFER | DM_IN_PROMPT | DM_OUT_BUFFER)
        if res != IDOK:
            return None
        return bytes(buf_out.raw)
    finally:
        winspool.ClosePrinter(handle)


def parse_devmode(dm: bytes) -> dict:
    """DEVMODE 바이트에서 인쇄에 쓰는 값만 뽑는다. 드라이버가 지정하지 않은 항목은 들어있지 않다."""
    import struct
    fields = struct.unpack_from("<I", dm, _DM_OFF["fields"])[0]
    short = lambda key: struct.unpack_from("<h", dm, _DM_OFF[key])[0]
    out = {}
    if fields & _DMF_ORIENTATION:
        out["orientation"] = short("orientation")        # 1=세로, 2=가로
    if fields & _DMF_PAPERSIZE:
        out["paper"] = short("paper")                    # DMPAPER_* 코드 (9=A4, 8=A3 …)
    if fields & _DMF_DEFAULTSOURCE:
        out["source"] = short("source")                  # DMBIN_* 코드 (드라이버 고유 트레이는 256 이상)
    if fields & _DMF_COLOR:
        out["color"] = short("color")                    # 1=흑백, 2=컬러
    if fields & _DMF_DUPLEX:
        out["duplex"] = short("duplex")                  # 1=안 함, 2=긴 쪽, 3=짧은 쪽
    return out


def driver_item_names(printer_name: str) -> dict:
    """드라이버가 알려주는 용지/트레이의 실제 이름표: {'paper': {코드: 이름}, 'source': {코드: 이름}}."""
    import ctypes
    out = {"paper": {}, "source": {}}
    if sys.platform != "win32":
        return out
    try:
        dc = ctypes.WinDLL("winspool.drv").DeviceCapabilitiesW
        dc.argtypes = [ctypes.c_wchar_p, ctypes.c_wchar_p, ctypes.c_ushort, ctypes.c_void_p, ctypes.c_void_p]
        dc.restype = ctypes.c_int
        for key, codes_id, names_id, name_len in (("paper", 2, 16, 64), ("source", 6, 12, 24)):
            n = dc(printer_name, None, codes_id, None, None)
            if n <= 0:
                continue
            codes = (ctypes.c_ushort * n)()
            names = ctypes.create_unicode_buffer(n * name_len)
            dc(printer_name, None, codes_id, ctypes.addressof(codes), None)
            dc(printer_name, None, names_id, ctypes.addressof(names), None)
            base = ctypes.addressof(names)
            for i in range(n):
                out[key][codes[i]] = ctypes.wstring_at(base + i * name_len * 2, name_len).split("\0")[0]
    except Exception:
        pass
    return out


def apply_devmode_to_printer(printer: "QPrinter", info: dict) -> dict:
    """parse_devmode 결과를 QPrinter에 옮긴다(용지 크기, 급지 트레이, 방향, 색상).
    반환: 실제로 반영 못 한 항목 이름 목록을 담은 {'failed': [...]}."""
    failed = []
    engine = printer.printEngine()
    # 용지/트레이는 Windows 코드를 그대로 넘겨서(드라이버 고유 용지·트레이 포함) 정확히 그 값이 쓰이게 한다
    if "paper" in info:
        try:
            engine.setProperty(QPrintEngine.PPK_WindowsPageSize, int(info["paper"]))
        except Exception:
            failed.append("용지")
    if "source" in info:
        try:
            engine.setProperty(QPrintEngine.PPK_PaperSource, int(info["source"]))
            if int(engine.property(QPrintEngine.PPK_PaperSource)) != int(info["source"]):
                failed.append("트레이")  # 설정을 되읽어 봤을 때 값이 다르면 반영되지 않은 것
        except Exception:
            failed.append("트레이")
    if "orientation" in info:
        printer.setOrientation(QPrinter.Landscape if info["orientation"] == 2 else QPrinter.Portrait)
    if "color" in info:
        printer.setColorMode(QPrinter.GrayScale if info["color"] == 1 else QPrinter.Color)
    return {"failed": failed}


class PrintOptionsDialog(QDialog):
    """Ctrl+P로 여는 상세 인쇄 설정 대화상자."""

    PREVIEW_LONG_SIDE = 300  # 미리보기 용지 그림의 긴 변(px)

    def __init__(self, parent, total_pages: int, current_page_1indexed: int):
        super().__init__(parent)
        self.win = parent  # 문서/렌더링 함수 접근용
        self.setWindowTitle("인쇄")
        self.total_pages = total_pages
        self.current_page_1indexed = current_page_1indexed

        outer_layout = QVBoxLayout(self)
        content_row = QHBoxLayout()
        outer_layout.addLayout(content_row)

        layout = QVBoxLayout()  # 왼쪽: 옵션들
        content_row.addLayout(layout)

        # ---- 오른쪽: 미리보기 ----
        preview_col = QVBoxLayout()
        preview_title = QLabel("미리보기")
        preview_title.setStyleSheet("font-weight: bold;")
        preview_col.addWidget(preview_title)
        self.preview_label = QLabel()
        self.preview_label.setAlignment(Qt.AlignCenter)
        # 가로 방향 미리보기(약 300px)도 잘리지 않도록 폭/높이를 넉넉하게 잡는다
        self.preview_label.setMinimumSize(self.PREVIEW_LONG_SIDE + 20, self.PREVIEW_LONG_SIDE + 20)
        self.preview_label.setStyleSheet(f"background-color: {THEME['bg2']}; border: 1px solid {THEME['line']};")
        preview_col.addWidget(self.preview_label)
        # 미리보기 페이지 넘기기: 마우스 휠 또는 ◀ ▶ 버튼 (인쇄 대상 페이지들을 차례로 확인)
        self._preview_pos = 0
        nav_row = QHBoxLayout()
        self.preview_prev_btn = QPushButton("◀")
        self.preview_next_btn = QPushButton("▶")
        for b in (self.preview_prev_btn, self.preview_next_btn):
            b.setFixedWidth(34)
            b.setFocusPolicy(Qt.NoFocus)  # Enter/스페이스가 이 버튼으로 새어 인쇄가 눌리는 일을 막음
        self.preview_prev_btn.clicked.connect(lambda: self._step_preview(-1))
        self.preview_next_btn.clicked.connect(lambda: self._step_preview(1))
        self.preview_page_label = QLabel("")
        self.preview_page_label.setAlignment(Qt.AlignCenter)
        nav_row.addWidget(self.preview_prev_btn)
        nav_row.addWidget(self.preview_page_label, stretch=1)
        nav_row.addWidget(self.preview_next_btn)
        preview_col.addLayout(nav_row)
        self.preview_label.setToolTip("마우스 휠로 페이지를 넘겨볼 수 있습니다")
        self.preview_label.installEventFilter(self)
        preview_col.addStretch()
        content_row.addLayout(preview_col)

        # ---- 프린터 선택 ----
        printer_group = QGroupBox("프린터")
        printer_outer = QVBoxLayout(printer_group)
        printer_layout = QHBoxLayout()
        printer_outer.addLayout(printer_layout)
        self._settings_printer = None  # [용지/트레이 설정]을 거친 QPrinter (인쇄할 때 그대로 재사용)
        self._settings_printer_name = None  # 위 설정이 어느 프린터용이었는지
        self._settings_summary = ""         # 프린터 칸 아래에 표시할 설정 요약
        self._devmode = None                # 드라이버 설정 화면에서 마지막으로 정한 값(다시 열 때 초기값으로 사용)
        self.printer_combo = QComboBox()
        printers = QPrinterInfo.availablePrinters()
        # 예전에(이 대화상자나 Enter 즉시인쇄에서) 골라뒀던 프린터가 있으면 그걸 우선,
        # 없으면 시스템 기본 프린터를 기본 선택으로 사용
        preferred_name = None
        if self.win is not None and hasattr(self.win, "settings"):
            preferred_name = self.win.settings.value("preferred_printer", None)
        default_name = preferred_name or QPrinterInfo.defaultPrinter().printerName()
        default_index = 0
        for i, p in enumerate(printers):
            self.printer_combo.addItem(p.printerName())
            if p.printerName() == default_name:
                default_index = i
        if printers:
            self.printer_combo.setCurrentIndex(default_index)
        self.printer_combo.currentIndexChanged.connect(self._update_duplex_availability)
        self.printer_combo.currentIndexChanged.connect(self._reset_printer_settings)
        printer_layout.addWidget(self.printer_combo, stretch=1)
        self.printer_settings_btn = QPushButton("설정")
        self.printer_settings_btn.setToolTip("프린터 드라이버의 설정 화면(용지, 트레이, 화질 등)을 엽니다")
        self.printer_settings_btn.setEnabled(bool(printers))
        self.printer_settings_btn.clicked.connect(self._open_printer_settings)
        printer_layout.addWidget(self.printer_settings_btn)
        self.printer_settings_label = QLabel("")
        self.printer_settings_label.setStyleSheet(f"color: {THEME['dim']};")
        self.printer_settings_label.hide()
        printer_outer.addWidget(self.printer_settings_label)
        layout.addWidget(printer_group)

        # ---- 인쇄 범위 ----
        range_group = QGroupBox("인쇄 범위")
        range_layout = QVBoxLayout(range_group)
        self.range_all_radio = ChoiceCard("모두", compact=True)
        self.range_current_radio = ChoiceCard(f"현재 페이지 ({current_page_1indexed})", compact=True)
        self.range_custom_radio = ChoiceCard("페이지 지정", compact=True, fit=True)
        self.range_all_radio.setChecked(True)

        range_layout.addWidget(self.range_all_radio)
        range_layout.addWidget(self.range_current_radio)

        custom_row = QHBoxLayout()
        custom_row.addWidget(self.range_custom_radio)
        self.range_from_spin = QSpinBox()
        self.range_from_spin.setRange(1, total_pages)
        self.range_from_spin.setValue(1)
        self.range_to_spin = QSpinBox()
        self.range_to_spin.setRange(1, total_pages)
        self.range_to_spin.setValue(total_pages)
        custom_row.addWidget(self.range_from_spin)
        custom_row.addWidget(QLabel("~"))
        custom_row.addWidget(self.range_to_spin)
        custom_row.addStretch()
        range_layout.addLayout(custom_row)

        # ---- 부수 ----
        copies_row = QHBoxLayout()
        copies_row.addWidget(QLabel("부수"))
        self.copies_spin = QSpinBox()
        self.copies_spin.setRange(1, 99)
        self.copies_spin.setValue(1)
        copies_row.addWidget(self.copies_spin)
        copies_row.addWidget(QLabel("부"))
        copies_row.addStretch()
        range_layout.addLayout(copies_row)

        layout.addWidget(range_group)

        range_btn_group = QButtonGroup(self)
        for rb in (self.range_all_radio, self.range_current_radio, self.range_custom_radio):
            range_btn_group.addButton(rb)

        def sync_range_spin_enabled():
            enabled = self.range_custom_radio.isChecked()
            self.range_from_spin.setEnabled(enabled)
            self.range_to_spin.setEnabled(enabled)

        self.range_all_radio.toggled.connect(lambda: sync_range_spin_enabled())
        self.range_current_radio.toggled.connect(lambda: sync_range_spin_enabled())
        self.range_custom_radio.toggled.connect(lambda: sync_range_spin_enabled())
        sync_range_spin_enabled()

        # ---- 방향 ----
        orient_group = QGroupBox("방향")
        orient_layout = QHBoxLayout(orient_group)
        self.portrait_radio = ChoiceCard("세로", compact=True)
        self.landscape_radio = ChoiceCard("가로", compact=True)
        self.portrait_radio.setChecked(True)
        orient_layout.addWidget(self.portrait_radio)
        orient_layout.addWidget(self.landscape_radio)
        layout.addWidget(orient_group)
        orient_btn_group = QButtonGroup(self)
        orient_btn_group.addButton(self.portrait_radio)
        orient_btn_group.addButton(self.landscape_radio)

        # ---- 모아찍기 (한 면에 2쪽씩) ----
        collate_group = QGroupBox("모아찍기")
        collate_layout = QVBoxLayout(collate_group)
        two_up_row, self.two_up_checkbox = switch_row(
            "한 면에 2쪽씩 인쇄", False, sub="두 쪽을 좌우로 나란히 배치합니다")
        collate_layout.addWidget(two_up_row)
        layout.addWidget(collate_group)

        # ---- 페이지 번호 (원본 PDF는 그대로 두고, 인쇄 시점에만 덧씌워 그림) ----
        page_number_group = QGroupBox("페이지 번호")
        page_number_layout = QGridLayout(page_number_group)
        page_number_layout.setHorizontalSpacing(8)
        page_number_layout.setVerticalSpacing(6)

        settings = self.win.settings if (self.win is not None and hasattr(self.win, "settings")) else None
        # "페이지 번호 넣기" 자체는 매번 꺼진 채로 시작한다 — 실수로 계속 번호가 찍히는
        # 걸 막기 위한 안전장치. (위치/서식/글꼴/크기/여백 같은 세부 설정은 이전 값을 그대로 기억함)
        default_enabled = False
        default_position = settings.value("page_number_position", "bottom_center") if settings else "bottom_center"
        default_format = settings.value("page_number_format", "number") if settings else "number"
        default_font_family = settings.value("page_number_font_family", "맑은 고딕") if settings else "맑은 고딕"
        default_font_size = settings.value("page_number_font_size", 12, type=int) if settings else 12
        default_margin = settings.value("page_number_margin", 12, type=int) if settings else 12

        page_number_row, self.page_number_checkbox = switch_row("페이지 번호 넣기", default_enabled)
        page_number_layout.addWidget(page_number_row, 0, 0, 1, 4)

        # 위치
        self._page_number_positions = [
            ("하단 가운데", "bottom_center"),
            ("하단 오른쪽", "bottom_right"),
            ("하단 왼쪽", "bottom_left"),
            ("상단 가운데", "top_center"),
            ("상단 오른쪽", "top_right"),
            ("상단 왼쪽", "top_left"),
        ]
        self.page_number_position_combo = QComboBox()
        for label, code in self._page_number_positions:
            self.page_number_position_combo.addItem(label, code)
        idx = next((i for i, (_, c) in enumerate(self._page_number_positions) if c == default_position), 0)
        self.page_number_position_combo.setCurrentIndex(idx)
        page_number_layout.addWidget(QLabel("위치"), 1, 0)
        page_number_layout.addWidget(self.page_number_position_combo, 1, 1)

        # 서식: 1 / - 1 - / 1 / n
        self._page_number_formats = [
            ("1", "number"),
            ("- 1 -", "dash"),
            ("1 / n", "number_total"),
        ]
        self.page_number_format_combo = QComboBox()
        for label, code in self._page_number_formats:
            self.page_number_format_combo.addItem(label, code)
        idx = next((i for i, (_, c) in enumerate(self._page_number_formats) if c == default_format), 0)
        self.page_number_format_combo.setCurrentIndex(idx)
        page_number_layout.addWidget(QLabel("서식"), 1, 2)
        page_number_layout.addWidget(self.page_number_format_combo, 1, 3)

        # 글꼴
        self.page_number_font_combo = QFontComboBox()
        self.page_number_font_combo.setCurrentFont(QFont(default_font_family))
        page_number_layout.addWidget(QLabel("글꼴"), 2, 0)
        page_number_layout.addWidget(self.page_number_font_combo, 2, 1)

        # 크기 (pt)
        self.page_number_font_size_spin = QSpinBox()
        self.page_number_font_size_spin.setRange(6, 72)
        self.page_number_font_size_spin.setSuffix(" pt")
        self.page_number_font_size_spin.setValue(default_font_size)
        page_number_layout.addWidget(QLabel("크기"), 2, 2)
        page_number_layout.addWidget(self.page_number_font_size_spin, 2, 3)

        # 여백 (pt) — 페이지 가장자리로부터 번호까지의 거리
        self.page_number_margin_spin = QSpinBox()
        self.page_number_margin_spin.setRange(0, 100)
        self.page_number_margin_spin.setSuffix(" pt")
        self.page_number_margin_spin.setValue(default_margin)
        page_number_layout.addWidget(QLabel("여백"), 3, 0)
        page_number_layout.addWidget(self.page_number_margin_spin, 3, 1)

        # (레이아웃 배치 순서는 아래 "양면 인쇄" 다음으로 미룸 — page_number_group은 만들어두고 나중에 addWidget)
        self._page_number_sub_controls = [
            self.page_number_position_combo, self.page_number_format_combo,
            self.page_number_font_combo, self.page_number_font_size_spin,
            self.page_number_margin_spin,
        ]

        def sync_page_number_controls_enabled():
            enabled = self.page_number_checkbox.isChecked()
            for w in self._page_number_sub_controls:
                w.setEnabled(enabled)
        self.page_number_checkbox.toggled.connect(sync_page_number_controls_enabled)
        sync_page_number_controls_enabled()

        # ---- 양면 인쇄 ----
        duplex_group = QGroupBox("양면 인쇄")
        duplex_layout = QVBoxLayout(duplex_group)
        self.duplex_none_radio = ChoiceCard("안 함", compact=True)
        self.duplex_long_radio = ChoiceCard("긴 쪽으로 넘김", compact=True)
        self.duplex_short_radio = ChoiceCard("짧은 쪽으로 넘김", compact=True)
        self.duplex_none_radio.setChecked(True)
        duplex_layout.addWidget(self.duplex_none_radio)
        duplex_layout.addWidget(self.duplex_long_radio)
        duplex_layout.addWidget(self.duplex_short_radio)
        layout.addWidget(duplex_group)
        duplex_btn_group = QButtonGroup(self)
        for rb in (self.duplex_none_radio, self.duplex_long_radio, self.duplex_short_radio):
            duplex_btn_group.addButton(rb)

        # ---- 페이지 번호 (양면 인쇄 다음, 맨 아래에 배치) ----
        layout.addWidget(page_number_group)

        # ---- 확인/취소 ----
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("확인")
        buttons.button(QDialogButtonBox.Cancel).setText("취소")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        outer_layout.addWidget(buttons)

        self._update_duplex_availability()

        # 옵션이 바뀔 때마다 미리보기 갱신
        for rb in (self.range_all_radio, self.range_current_radio, self.range_custom_radio):
            rb.toggled.connect(self._update_preview)
        self.range_from_spin.valueChanged.connect(self._update_preview)
        self.range_to_spin.valueChanged.connect(self._update_preview)
        self.portrait_radio.toggled.connect(self._update_preview)
        self.landscape_radio.toggled.connect(self._update_preview)
        self.two_up_checkbox.toggled.connect(self._update_preview)
        self.page_number_checkbox.toggled.connect(self._update_preview)
        self.page_number_position_combo.currentIndexChanged.connect(self._update_preview)
        self.page_number_format_combo.currentIndexChanged.connect(self._update_preview)
        self.page_number_font_combo.currentFontChanged.connect(self._update_preview)
        self.page_number_font_size_spin.valueChanged.connect(self._update_preview)
        self.page_number_margin_spin.valueChanged.connect(self._update_preview)

        self._update_preview()

    # Qt가 아는 표준 급지 구분 중 뜻이 분명한 것만 이름을 붙인다. 드라이버 고유 트레이는 Qt가
    # 정확히 구분하지 못하고 비슷한 값(예: OnlyOne)으로 돌려줄 수 있어서, 그런 값은 이름을
    # 단정하지 않고 "프린터 드라이버 설정"으로만 표시한다.
    _PAPER_SOURCE_NAMES = {
        QPrinter.Auto: "자동 선택", QPrinter.Lower: "아래쪽 트레이",
        QPrinter.Middle: "가운데 트레이", QPrinter.Manual: "수동 급지", QPrinter.Cassette: "카세트",
    }  # (Qt에서 Upper와 OnlyOne은 같은 값(0)이라 기본 상태와 구분할 수 없어 제외)

    def _open_printer_settings(self):
        """[설정]: 선택된 프린터 드라이버의 자체 설정 화면(인쇄 기본 설정)을 바로 연다.
        거기서 정한 용지·트레이·방향·색상은 이 대화상자에서 [OK]를 눌러 인쇄할 때 적용된다.
        (Enter 즉시인쇄에는 이어지지 않고 항상 프린터 기본 설정으로 인쇄됨)
        Windows가 아니거나 드라이버 화면을 못 열면, 운영체제의 인쇄 창을 대신 연다.
        Shift를 누른 채 누르면 일부러 그 인쇄 창 방식으로 연다(드라이버 고유 옵션까지 통째로 넘기고 싶을 때)."""
        name = self.printer_combo.currentText()
        if not name:
            return
        if sys.platform == "win32" and not (QApplication.keyboardModifiers() & Qt.ShiftModifier):
            try:
                devmode = show_driver_properties(name, int(self.winId()), self._devmode)
            except Exception:
                devmode = False  # 드라이버 화면 호출 실패 -> 아래에서 운영체제 인쇄 창으로 대체
            if devmode is None:
                return  # 사용자가 취소
            if devmode:
                self._apply_driver_devmode(name, devmode)
                return
        self._open_printer_settings_qt(name)

    def _apply_driver_devmode(self, name, devmode):
        printer = self._settings_printer
        if printer is None or self._settings_printer_name != name:
            printer = QPrinter(QPrinter.HighResolution)
            printer.setPrinterName(name)
        info = parse_devmode(devmode)
        result = apply_devmode_to_printer(printer, info)
        self._settings_printer = printer
        self._settings_printer_name = name
        self._devmode = devmode
        # 설정 화면에서 바꾼 방향/양면을 이 대화상자의 선택에도 반영(인쇄 시에는 이 선택이 최종값)
        if "orientation" in info:
            (self.landscape_radio if info["orientation"] == 2 else self.portrait_radio).setChecked(True)
        if "duplex" in info:
            radio = {2: self.duplex_long_radio, 3: self.duplex_short_radio}.get(info["duplex"], self.duplex_none_radio)
            if radio.isEnabled():
                radio.setChecked(True)
        # 요약 표시: 드라이버가 알려주는 실제 용지/트레이 이름으로
        names = driver_item_names(name)
        parts = []
        if "paper" in info:
            parts.append("용지: " + names["paper"].get(info["paper"], f"코드 {info['paper']}"))
        if "source" in info:
            parts.append("급지: " + names["source"].get(info["source"], f"코드 {info['source']}"))
        if "color" in info:
            parts.append("흑백" if info["color"] == 1 else "컬러")
        text = "  ·  ".join(parts) if parts else "프린터 설정 적용됨"
        if result["failed"]:
            text += f"  (※ {', '.join(result['failed'])} 설정은 반영되지 않았을 수 있습니다)"
        self._settings_summary = text
        self._refresh_printer_settings_label()

    def _open_printer_settings_qt(self, name):
        """운영체제(Qt)의 인쇄 창을 열어 설정한다. 창 안의 [기본 설정(속성)] 버튼으로 드라이버 화면에 들어간다."""
        printer = self._settings_printer
        if printer is None or self._settings_printer_name != name:
            printer = QPrinter(QPrinter.HighResolution)
            printer.setPrinterName(name)
            printer.setOrientation(self.get_orientation())
        dlg = QPrintDialog(printer, self)
        dlg.setWindowTitle("프린터 설정")
        # 범위·부수는 이 앱의 인쇄 대화상자에서 따로 정하므로, 운영체제 창에서는 최대한 숨긴다
        dlg.setOptions(QAbstractPrintDialog.PrintDialogOptions())
        if dlg.exec_() != QDialog.Accepted:
            return
        # 운영체제 창에서 다른 프린터를 골랐다면 이 대화상자의 프린터 선택도 맞춰준다
        chosen = printer.printerName()
        if chosen and chosen != name:
            idx = self.printer_combo.findText(chosen)
            if idx >= 0:
                self.printer_combo.setCurrentIndex(idx)  # (이때 이전 설정이 초기화되므로 아래에서 다시 저장)
                name = chosen
        self._settings_printer = printer
        self._settings_printer_name = name
        self._devmode = None
        # 설정 화면에서 방향을 바꿨다면 이 대화상자의 방향 선택에도 반영(인쇄 시에는 이 선택이 최종값)
        if printer.orientation() == QPrinter.Landscape:
            self.landscape_radio.setChecked(True)
        else:
            self.portrait_radio.setChecked(True)
        try:
            paper = printer.pageLayout().pageSize().name()
        except Exception:
            paper = "?"
        tray = self._PAPER_SOURCE_NAMES.get(printer.paperSource(), "프린터 드라이버 설정")
        self._settings_summary = f"용지: {paper}  ·  급지: {tray}"
        self._refresh_printer_settings_label()

    def _refresh_printer_settings_label(self):
        if self._settings_printer is None:
            self.printer_settings_label.hide()
            return
        self.printer_settings_label.setText(self._settings_summary)
        self.printer_settings_label.show()

    def _reset_printer_settings(self):
        """프린터를 바꾸면 이전 프린터에서 정한 설정은 버린다(프린터마다 지원 항목이 다름)."""
        self._settings_printer = None
        self._settings_printer_name = None
        self._devmode = None
        self._refresh_printer_settings_label()

    def get_configured_printer(self):
        """[용지/트레이 설정]을 거쳤다면 그 QPrinter(선택된 프린터용), 아니면 None."""
        if self._settings_printer is not None and \
                self._settings_printer_name == self.printer_combo.currentText():
            return self._settings_printer
        return None

    def _update_duplex_availability(self):
        """선택된 프린터가 양면 인쇄를 지원하는지 확인해서, 지원 안 하면 옵션을 비활성화."""
        name = self.printer_combo.currentText()
        supports_duplex = False
        for p in QPrinterInfo.availablePrinters():
            if p.printerName() == name:
                try:
                    modes = p.supportedDuplexModes()
                    supports_duplex = QPrinter.DuplexLongSide in modes or QPrinter.DuplexShortSide in modes
                except Exception:
                    supports_duplex = False
                break
        self.duplex_long_radio.setEnabled(supports_duplex)
        self.duplex_short_radio.setEnabled(supports_duplex)
        if not supports_duplex:
            self.duplex_none_radio.setChecked(True)

    def _step_preview(self, direction: int):
        """미리보기를 이전(-1)/다음(+1) 페이지(2쪽씩 모드에서는 한 면)로 넘긴다."""
        step = 2 if self.get_two_up() else 1
        self._preview_pos += direction * step
        self._update_preview()  # 범위를 벗어난 위치는 여기서 알아서 보정됨

    def eventFilter(self, obj, event):
        if obj is self.preview_label and event.type() == QEvent.Wheel:
            dy = event.angleDelta().y()
            if dy:
                self._step_preview(-1 if dy > 0 else 1)  # 휠 위로 = 이전 페이지
            return True
        return super().eventFilter(obj, event)

    def _update_preview(self):
        """지금 선택된 옵션(방향/2쪽씩/범위)대로 실제 인쇄될 모습을 미리 그려서 보여준다(휠/버튼으로 페이지 넘김)."""
        if self.win is None or getattr(self.win, "doc", None) is None:
            return
        pages = self.get_page_list()
        if not pages:
            self.preview_label.clear()
            self.preview_page_label.setText("")
            self.preview_prev_btn.setEnabled(False)
            self.preview_next_btn.setEnabled(False)
            return

        # 지금 보여줄 위치: 범위/모아찍기 설정이 바뀌어 범위를 벗어났으면 맞춰 당기고, 2쪽씩이면 짝수 칸에 맞춘다
        step = 2 if self.get_two_up() else 1
        self._preview_pos = max(0, min(self._preview_pos, (len(pages) - 1) // step * step))
        self._preview_pos -= self._preview_pos % step
        pos = self._preview_pos
        last = min(pos + step, len(pages))
        self.preview_page_label.setText(
            f"{pos + 1} / {len(pages)}쪽" if last - pos == 1 else f"{pos + 1}–{last} / {len(pages)}쪽")
        self.preview_prev_btn.setEnabled(pos > 0)
        self.preview_next_btn.setEnabled(last < len(pages))

        landscape = self.landscape_radio.isChecked()
        long_side, short_side = self.PREVIEW_LONG_SIDE, int(self.PREVIEW_LONG_SIDE * 0.71)  # A4 비율(약 1:1.41)
        canvas_w, canvas_h = (long_side, short_side) if landscape else (short_side, long_side)

        pix = QPixmap(canvas_w, canvas_h)
        pix.fill(QColor(THEME["bg2"]))
        painter = QPainter(pix)
        painter.setRenderHint(QPainter.Antialiasing)

        margin = 4
        paper_rect = QRect(margin, margin, canvas_w - margin * 2, canvas_h - margin * 2)
        # 종이 그림자
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor(0, 0, 0, 40))
        painter.drawRect(paper_rect.adjusted(3, 3, 3, 3))
        # 종이 본체
        painter.setBrush(QColor("white"))
        painter.setPen(QPen(QColor(THEME["page_border"]), 1))
        painter.drawRect(paper_rect)

        if self.get_two_up():
            gap = 4
            half_w = (paper_rect.width() - gap) // 2
            left_rect = QRect(paper_rect.x(), paper_rect.y(), half_w, paper_rect.height())
            right_rect = QRect(paper_rect.x() + half_w + gap, paper_rect.y(), half_w, paper_rect.height())
            self._draw_preview_page(painter, left_rect, pages[pos])
            if pos + 1 < len(pages):
                self._draw_preview_page(painter, right_rect, pages[pos + 1])
        else:
            self._draw_preview_page(painter, paper_rect, pages[pos])

        painter.end()
        self.preview_label.setPixmap(pix)

    def _draw_preview_page(self, painter, target_rect: QRect, page_num_1indexed: int):
        img = self.win._render_page_image(page_num_1indexed, scale=0.6)  # 미리보기용이라 저해상도로 충분
        scaled_size = img.size()
        scaled_size.scale(target_rect.size(), Qt.KeepAspectRatio)
        x_off = target_rect.x() + (target_rect.width() - scaled_size.width()) // 2
        y_off = target_rect.y() + (target_rect.height() - scaled_size.height()) // 2
        painter.save()
        painter.setViewport(x_off, y_off, scaled_size.width(), scaled_size.height())
        painter.setWindow(img.rect())
        painter.drawImage(0, 0, img)
        painter.restore()
        if self.get_page_number_enabled():
            page = self.win.doc[page_num_1indexed - 1]
            page_height_pt = page.rect.height
            page_rect = QRect(x_off, y_off, scaled_size.width(), scaled_size.height())
            px_per_pt = (scaled_size.height() / page_height_pt) if page_height_pt else 1.0
            text = _format_page_number(self.get_page_number_format(), page_num_1indexed, self.total_pages)
            _draw_page_number_overlay(
                painter, page_rect, text, self.get_page_number_position(),
                self.get_page_number_font_family(), self.get_page_number_font_size(),
                self.get_page_number_margin(), px_per_pt,
            )

    def get_page_list(self):
        """1부터 시작하는 페이지 번호 리스트로, 실제 인쇄할 페이지들을 반환."""
        if self.range_all_radio.isChecked():
            return list(range(1, self.total_pages + 1))
        if self.range_current_radio.isChecked():
            return [self.current_page_1indexed]
        lo = min(self.range_from_spin.value(), self.range_to_spin.value())
        hi = max(self.range_from_spin.value(), self.range_to_spin.value())
        return list(range(lo, hi + 1))

    def get_copies(self):
        return self.copies_spin.value()

    def get_printer_name(self):
        return self.printer_combo.currentText()

    def get_orientation(self):
        return QPrinter.Landscape if self.landscape_radio.isChecked() else QPrinter.Portrait

    def get_two_up(self):
        return self.two_up_checkbox.isChecked()

    def get_page_number_enabled(self):
        return self.page_number_checkbox.isChecked()

    def get_page_number_position(self):
        return self.page_number_position_combo.currentData()

    def get_page_number_format(self):
        return self.page_number_format_combo.currentData()

    def get_page_number_font_family(self):
        return self.page_number_font_combo.currentFont().family()

    def get_page_number_font_size(self):
        return self.page_number_font_size_spin.value()

    def get_page_number_margin(self):
        return self.page_number_margin_spin.value()

    def get_duplex_mode(self):
        if self.duplex_long_radio.isChecked():
            return QPrinter.DuplexLongSide
        if self.duplex_short_radio.isChecked():
            return QPrinter.DuplexShortSide
        return QPrinter.DuplexNone


class MergeDialog(QDialog):
    """병합할 PDF들을 고르고 합칠 순서를 정하는 대화상자.

    파일을 추가할 때마다 그 자리에서 바로 열어서(암호가 걸려 있으면 암호도 그때 물어봄)
    쪽수를 확인해 목록에 보여준다. 목록은 위에서 아래 순서 그대로 병합되며, 드래그하거나
    [위로]/[아래로] 버튼으로 순서를 바꿀 수 있다. (운영체제 파일 선택창은 클릭한 순서가 아니라
    이름순으로 돌려주기 때문에, 순서를 정하는 단계가 따로 필요하다.)
    각 항목은 열어둔 fitz 문서를 함께 들고 있고, 대화상자를 닫을 때(취소 시) 자동으로
    닫는다. 병합을 확정한 경우에는 호출한 쪽이 close_all_docs()로 정리한다."""

    _PATH_ROLE = Qt.UserRole
    _DOC_ROLE = Qt.UserRole + 1

    def __init__(self, parent, open_pdf_func, start_dir: str = ""):
        super().__init__(parent)
        self.setWindowTitle("PDF 병합")
        self.resize(560, 420)
        self.setAcceptDrops(True)  # 파일 탐색기에서 PDF를 끌어다 놓아 추가할 수 있도록
        self._open_pdf = open_pdf_func  # 경로 -> 인증까지 끝난 fitz 문서 또는 None
        self.last_dir = start_dir

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("PDF 파일을 추가하세요. 목록의 순서대로 병합됩니다."))

        body = QHBoxLayout()
        self.list = QListWidget()
        self.list.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.list.setDragDropMode(QAbstractItemView.InternalMove)  # 드래그로 순서 변경
        self.list.itemSelectionChanged.connect(self._refresh_state)
        self.list.model().rowsMoved.connect(self._refresh_state)
        body.addWidget(self.list, stretch=1)

        side = QVBoxLayout()
        self.add_btn = QPushButton("파일 추가...")
        self.remove_btn = QPushButton("제거")
        self.up_btn = QPushButton("▲ 위로")
        self.down_btn = QPushButton("▼ 아래로")
        self.add_btn.clicked.connect(self._add_files)
        self.remove_btn.clicked.connect(self._remove_selected)
        self.up_btn.clicked.connect(lambda: self._move_selected(-1))
        self.down_btn.clicked.connect(lambda: self._move_selected(1))
        for b in (self.add_btn, self.remove_btn, self.up_btn, self.down_btn):
            side.addWidget(b)
        side.addStretch()
        body.addLayout(side)
        layout.addLayout(body, stretch=1)

        self.summary_label = QLabel("")
        layout.addWidget(self.summary_label)

        self.buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.buttons.button(QDialogButtonBox.Ok).setText("병합")
        self.buttons.button(QDialogButtonBox.Cancel).setText("취소")
        self.buttons.accepted.connect(self.accept)
        self.buttons.rejected.connect(self.reject)
        layout.addWidget(self.buttons)
        self._refresh_state()

    # ---------- 목록 조작 ----------
    def _add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "병합할 PDF 선택", self.last_dir, "PDF Files (*.pdf)")
        self._add_paths(paths)

    def _add_paths(self, paths):
        """여러 파일을 한꺼번에 추가할 때 쓰는 공용 처리 — 파일 선택창(버튼)과 드래그앤드롭이
        똑같이 이 메서드를 거친다. 한 번에 여러 개를 추가하는 경우, 운영체제나 드래그 소스마다
        순서가 제각각이라(예: 끌어온 순서가 그대로 보장되지 않음) 파일명 기준으로 정렬해서
        항상 같은, 예측 가능한 순서로 들어가게 한다."""
        for path in sorted(paths, key=lambda p: os.path.basename(p).lower()):
            self.last_dir = os.path.dirname(path)
            doc = self._open_pdf(path)  # 손상/암호 취소면 None(안내창은 이 함수 안에서 이미 처리됨)
            if doc is None:
                continue
            if len(doc) == 0:
                doc.close()
                QMessageBox.warning(self, "PDF 병합", f"쪽이 없는 PDF라서 제외했습니다.\n{os.path.basename(path)}")
                continue
            item = QListWidgetItem(f"{os.path.basename(path)}  ({len(doc)}쪽)")
            item.setToolTip(path)
            item.setData(self._PATH_ROLE, path)
            item.setData(self._DOC_ROLE, doc)
            self.list.addItem(item)
        self._refresh_state()

    def dragEnterEvent(self, event):
        urls = event.mimeData().urls()
        if urls and any(u.toLocalFile().lower().endswith(".pdf") for u in urls):
            event.acceptProposedAction()

    def dropEvent(self, event):
        paths = [
            u.toLocalFile() for u in event.mimeData().urls()
            if u.toLocalFile().lower().endswith(".pdf")
        ]
        if paths:
            self._add_paths(paths)
        event.acceptProposedAction()

    def _remove_selected(self):
        for item in self.list.selectedItems():
            doc = item.data(self._DOC_ROLE)
            # 항목을 목록에서 먼저 빼고 나서 문서를 닫는다. 순서가 반대면, 항목이 빠지는 도중에
            # 돌아가는 화면 갱신이 이미 닫힌 문서의 쪽수를 읽으려다 오류가 난다.
            self.list.takeItem(self.list.row(item))
            if doc is not None:
                doc.close()
        self._refresh_state()

    def _move_selected(self, delta: int):
        rows = sorted(self.list.row(i) for i in self.list.selectedItems())
        if not rows:
            return
        if delta < 0:
            if rows[0] == 0:
                return
            order = rows
        else:
            if rows[-1] == self.list.count() - 1:
                return
            order = list(reversed(rows))
        for r in order:
            item = self.list.takeItem(r)
            self.list.insertItem(r + delta, item)
            item.setSelected(True)
        self._refresh_state()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Delete and self.list.hasFocus():
            self._remove_selected()
            return
        super().keyPressEvent(event)

    def _refresh_state(self, *args):
        count = self.list.count()
        total_pages = 0
        for i in range(count):
            doc = self.list.item(i).data(self._DOC_ROLE)
            if doc is not None and not doc.is_closed:  # 방어: 닫힌 문서는 쪽수를 읽을 수 없다
                total_pages += len(doc)
        self.summary_label.setText(f"{count}개 파일, 총 {total_pages}쪽" if count else "추가된 파일이 없습니다")
        has_sel = bool(self.list.selectedItems())
        self.remove_btn.setEnabled(has_sel)
        self.up_btn.setEnabled(has_sel)
        self.down_btn.setEnabled(has_sel)
        self.buttons.button(QDialogButtonBox.Ok).setEnabled(count >= 2)  # 1개만으로는 병합할 게 없음

    # ---------- 결과 / 정리 ----------
    def entries(self):
        """현재 목록 순서대로 [(경로, 열어둔 fitz 문서), ...]를 반환."""
        return [
            (self.list.item(i).data(self._PATH_ROLE), self.list.item(i).data(self._DOC_ROLE))
            for i in range(self.list.count())
        ]

    def close_all_docs(self):
        for _path, doc in self.entries():
            try:
                doc.close()
            except Exception:
                pass

    def reject(self):
        self.close_all_docs()  # 취소하면 열어뒀던 파일들을 전부 놓아준다(파일 잠김 방지)
        super().reject()


# ======================================================================
#  그림 -> PDF 변환
# ======================================================================
IMAGE_EXTS = (".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp")
A4_SHORT_PT, A4_LONG_PT = 595.0, 842.0   # A4(210×297mm)를 포인트(1/72인치) 단위로


def is_image_path(path: str) -> bool:
    return bool(path) and path.lower().endswith(IMAGE_EXTS)


def images_to_pdf(paths):
    """그림 파일들을 A4 한 장에 한 장씩 담은 새 PDF 문서로 만든다.

    - 가로로 긴 그림은 가로 A4에 담는다(고개를 돌려 보지 않아도 되도록).
    - 그림은 원래 비율을 그대로 두고 페이지 안에 가장 크게, 가운데에 놓는다.
      (A4로 통일하는 이유: 그림마다 크기가 제각각이면 인쇄할 때도, 다른 PDF와
      합칠 때도 쪽 크기가 들쭉날쭉해져서 다루기 어렵다)
    - 열지 못한 파일은 건너뛰고 목록으로 돌려준다.

    반환: (새 문서, 건너뛴 파일 목록)"""
    out = fitz.open()
    skipped = []
    for p in paths:
        try:
            with fitz.open(p) as img:        # 그림 파일도 fitz.open으로 크기를 읽을 수 있다
                rect = img[0].rect
                landscape = rect.width > rect.height
        except Exception:
            skipped.append(p)
            continue
        w, h = (A4_LONG_PT, A4_SHORT_PT) if landscape else (A4_SHORT_PT, A4_LONG_PT)
        page = out.new_page(width=w, height=h)
        try:
            page.insert_image(page.rect, filename=p, keep_proportion=True)
        except Exception:
            out.delete_page(-1)
            skipped.append(p)
    return out, skipped


# ======================================================================
#  HWP / HWPX -> PDF 변환 (한컴오피스 한글 COM 자동화, Windows 전용)
# ======================================================================
HWP_EXTS = (".hwp", ".hwpx")


def is_hwp_path(path: str) -> bool:
    return path.lower().endswith(HWP_EXTS)


def collect_hwp_files(inputs, recursive: bool = False):
    """파일/폴더 경로 목록에서 hwp·hwpx 파일만 모아 절대경로 목록으로 돌려준다.
    폴더는 안의 hwp/hwpx를 이름순으로 모으고(recursive면 하위 폴더까지), 한글이 만드는
    임시 파일('~$'로 시작)은 제외한다. 지원하지 않는 항목은 조용히 건너뛴다."""
    files = []
    for item in inputs:
        item = os.path.abspath(os.path.expanduser(item))
        if os.path.isdir(item):
            found = []
            if recursive:
                for root, _dirs, names in os.walk(item):
                    found += [os.path.join(root, n) for n in names]
            else:
                found = [os.path.join(item, n) for n in os.listdir(item)]
            files += sorted(
                (f for f in found
                 if os.path.isfile(f) and is_hwp_path(f) and not os.path.basename(f).startswith("~$")),
                key=lambda f: f.lower())
        elif os.path.isfile(item) and is_hwp_path(item):
            files.append(item)
    return files


def _unique_path(path: str, used=()) -> str:
    """이미 있거나(디스크) used에 들어 있는 이름이면 '이름_2.pdf', '이름_3.pdf'… 로 피한다."""
    base, ext = os.path.splitext(path)
    cand, n = path, 2
    while os.path.exists(cand) or cand.lower() in used:
        cand = f"{base}_{n}{ext}"
        n += 1
    return cand


def register_hwp_security_module() -> bool:
    """프로그램 폴더(또는 소스 옆)에 있는 한글 보안모듈 DLL(FilePathC*Module*.dll)을
    HKCU\\SOFTWARE\\HNC\\HwpAutomation\\Modules\\FilePathCheckerModule에 등록해
    한글 변환 때 뜨는 '파일 접근 허용' 경고창을 없앤다. 이미 같은 경로로 등록돼 있으면 아무것도 안 한다.
    설치 프로그램은 관리자 계정 기준으로 등록하므로, 실제 사용자 계정(HKCU)에는 여기서 한 번 더 등록한다.
    DLL이 없거나 등록에 실패하면 조용히 False(변환 자체는 경고창이 뜰 뿐 정상 동작)."""
    if sys.platform != "win32":
        return False
    try:
        import glob
        import winreg
        base = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) \
            else os.path.dirname(os.path.abspath(__file__))
        dirs = [base, getattr(sys, "_MEIPASS", base), os.path.join(base, "_internal")]
        dll = None
        for d in dirs:
            found = sorted(glob.glob(os.path.join(d, "FilePathC*Module*.dll")))
            if found:
                dll = os.path.abspath(found[0])
                break
        if not dll:
            return False
        key_path = r"SOFTWARE\HNC\HwpAutomation\Modules"
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, key_path, 0, winreg.KEY_READ | winreg.KEY_WRITE) as key:
            try:
                if winreg.QueryValueEx(key, "FilePathCheckerModule")[0] == dll:
                    return True
            except FileNotFoundError:
                pass
            winreg.SetValueEx(key, "FilePathCheckerModule", 0, winreg.REG_SZ, dll)
        return True
    except Exception:
        return False


class HancomConverter:
    """한컴오피스 한글을 COM으로 조종해 hwp/hwpx를 PDF로 저장한다.
    Windows + 한컴오피스 한글 + pywin32(pip install pywin32)가 필요하다.
    COM은 CoInitialize를 호출한 바로 그 스레드에서만 써야 하므로, 생성부터 close()까지
    반드시 같은 스레드(HwpConvertWorker.run)에서 사용한다."""

    def __init__(self, visible: bool = False):
        if sys.platform != "win32":
            raise RuntimeError("한글(한컴오피스) 변환은 Windows에서만 사용할 수 있습니다.")
        try:
            import pythoncom
            import win32com.client as wc
        except ImportError:
            raise RuntimeError("pywin32가 설치되어 있지 않습니다.\n설치: pip install pywin32")
        self._pythoncom = pythoncom
        pythoncom.CoInitialize()
        try:
            try:
                self.hwp = wc.gencache.EnsureDispatch("HWPFrame.HwpObject")
            except Exception:
                self.hwp = wc.Dispatch("HWPFrame.HwpObject")
        except Exception as e:
            pythoncom.CoUninitialize()
            raise RuntimeError(
                "한글(한컴오피스) 자동화를 시작할 수 없습니다.\n"
                f"원인: {e}\n\n한컴오피스 한글이 설치되어 있는지 확인해 주세요.")
        # 파일 접근 보안 팝업 방지 (보안모듈이 레지스트리에 등록되어 있어야 효과가 있음)
        register_hwp_security_module()
        try:
            self.hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        except Exception:
            pass
        try:
            self.hwp.XHwpWindows.Item(0).Visible = bool(visible)
        except Exception:
            pass

    def convert(self, src: str, dst: str):
        hwp = self.hwp
        if not hwp.Open(str(src), "", "lock:false;forceopen:true"):
            raise RuntimeError("문서를 열지 못했습니다.")
        try:
            if not hwp.SaveAs(str(dst), "PDF", ""):
                raise RuntimeError("PDF 저장에 실패했습니다.")
        finally:
            try:
                hwp.Clear(1)  # 변경 내용 버리고 문서 닫기
            except Exception:
                pass

    def close(self):
        try:
            self.hwp.Quit()
        except Exception:
            pass
        try:
            self._pythoncom.CoUninitialize()
        except Exception:
            pass


class HwpConvertWorker(QThread):
    """jobs [(원본 hwp, 저장할 pdf), ...]를 순서대로 변환하는 작업 스레드.
    한글 COM 호출은 오래 걸리고 화면을 얼려버리므로 화면 스레드와 분리해서 돌린다.
    file_finished의 status: 'ok' 성공 / 'fail' 실패 / 'skip' 건너뜀(이미 존재·취소)."""

    file_started = pyqtSignal(int)
    file_finished = pyqtSignal(int, str, str)  # (번호, status, 메시지)
    fatal = pyqtSignal(str)                    # 한글 자체를 못 띄운 경우

    converter_factory = HancomConverter  # (테스트에서 가짜 변환기로 바꿔 끼우는 지점)

    def __init__(self, jobs, visible=False, overwrite=False, parent=None):
        super().__init__(parent)
        self.jobs = list(jobs)
        self.visible = visible
        self.overwrite = overwrite
        self._cancel = False

    def cancel(self):
        """다음 파일부터 중단한다(이미 진행 중인 파일의 한글 작업은 끝날 때까지 기다려야 함)."""
        self._cancel = True

    def run(self):
        try:
            conv = self.converter_factory(self.visible)
        except Exception as e:
            self.fatal.emit(str(e))
            return
        try:
            for i, (src, dst) in enumerate(self.jobs):
                if self._cancel:
                    self.file_finished.emit(i, "skip", "취소됨")
                    continue
                if os.path.exists(dst) and not self.overwrite:
                    self.file_finished.emit(i, "skip", "이미 같은 이름의 PDF가 있음")
                    continue
                self.file_started.emit(i)
                try:
                    conv.convert(src, dst)
                    if not os.path.isfile(dst):
                        raise RuntimeError("PDF 파일이 만들어지지 않았습니다.")
                    self.file_finished.emit(i, "ok", dst)
                except Exception as e:
                    self.file_finished.emit(i, "fail", str(e))
        finally:
            conv.close()


class HwpToPdfDialog(QDialog):
    """[HWP-PDF 변환] 대화상자: 여러 한글 파일을 목록에 모아 한꺼번에 PDF로 바꾼다.
    파일/폴더 추가·끌어놓기, 순서 변경, 저장 폴더 선택, 덮어쓰기, 하나로 합치기,
    한글 창 표시 옵션을 제공한다."""

    _PATH_ROLE = Qt.UserRole
    _STATUS_TEXT = {"wait": "대기", "run": "변환 중", "ok": "완료", "fail": "실패", "skip": "건너뜀"}

    def __init__(self, parent, settings, initial_paths=None, start_dir: str = ""):
        super().__init__(parent)
        self.setWindowTitle("HWP-PDF 변환")
        self.resize(640, 520)
        self.setAcceptDrops(True)
        self.settings = settings
        self.last_dir = start_dir
        self._worker = None
        self._tmpdir = None
        self._jobs = []
        self._statuses = {}   # 항목 번호 -> (status, 메시지)
        self._merge_after = False
        self._fatal = None
        self.output_dir = None

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("한글(hwp, hwpx) 파일이나 폴더를 추가하세요. 끌어놓기도 됩니다."))
        sub = QLabel("한컴오피스 한글이 설치된 Windows에서만 동작합니다.")
        sub.setStyleSheet(f"color: {THEME['dim']}; font-size: 11px;")
        layout.addWidget(sub)

        body = QHBoxLayout()
        self.list = QListWidget()
        self.list.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.list.setDragDropMode(QAbstractItemView.InternalMove)
        self.list.itemSelectionChanged.connect(self._refresh_state)
        self.list.model().rowsMoved.connect(self._refresh_state)
        body.addWidget(self.list, stretch=1)
        side = QVBoxLayout()
        self.add_btn = QPushButton("파일 추가...")
        self.add_dir_btn = QPushButton("폴더 추가...")
        self.remove_btn = QPushButton("제거")
        self.up_btn = QPushButton("▲ 위로")
        self.down_btn = QPushButton("▼ 아래로")
        self.add_btn.clicked.connect(self._add_files)
        self.add_dir_btn.clicked.connect(self._add_folder)
        self.remove_btn.clicked.connect(self._remove_selected)
        self.up_btn.clicked.connect(lambda: self._move_selected(-1))
        self.down_btn.clicked.connect(lambda: self._move_selected(1))
        for b in (self.add_btn, self.add_dir_btn, self.remove_btn, self.up_btn, self.down_btn):
            side.addWidget(b)
        side.addStretch()
        body.addLayout(side)
        layout.addLayout(body, stretch=1)

        opt = QGroupBox("옵션")
        ov = QVBoxLayout(opt)
        self.same_dir_rb = ChoiceCard("원본과 같은 폴더에 저장", compact=True)
        self.custom_dir_rb = ChoiceCard("지정한 폴더에 저장", compact=True, fit=True)
        self._dir_group = QButtonGroup(self)   # 카드는 라디오와 달리 직접 묶어줘야 한다
        self._dir_group.setExclusive(True)
        for c in (self.same_dir_rb, self.custom_dir_rb):
            self._dir_group.addButton(c)
        outdir = self.settings.value("hwp_outdir", "") or ""
        (self.custom_dir_rb if outdir else self.same_dir_rb).setChecked(True)
        ov.addWidget(self.same_dir_rb)
        row = QHBoxLayout()
        row.addWidget(self.custom_dir_rb)
        self.outdir_edit = QLineEdit(outdir)
        self.outdir_edit.setReadOnly(True)
        self.browse_btn = QPushButton("찾아보기...")
        self.browse_btn.clicked.connect(self._browse_outdir)
        row.addWidget(self.outdir_edit, stretch=1)
        row.addWidget(self.browse_btn)
        ov.addLayout(row)
        self._opt_rows = []
        switches = []
        for text, on, sub in (
                ("폴더 추가 시 하위 폴더까지 포함", False, ""),
                ("같은 이름의 PDF가 있으면 덮어쓰기",
                 self.settings.value("hwp_overwrite", False, type=bool), "끄면 건너뜁니다"),
                ("목록 순서대로 PDF 하나로 합치기", False, "개별 PDF는 따로 저장하지 않습니다"),
                ("변환 중 한글 창 표시",
                 self.settings.value("hwp_show_window", False, type=bool),
                 "보안 확인창이 뜨는 경우 켜세요")):
            row_w, sw = switch_row(text, on, sub=sub)
            ov.addWidget(row_w)
            self._opt_rows.append(row_w)
            switches.append(sw)
        (self.recursive_cb, self.overwrite_cb,
         self.merge_cb, self.show_cb) = switches
        layout.addWidget(opt)

        # 변환은 한글이 통째로 처리해서 파일 하나의 진행률은 알 수 없다. 그래서 '멈춘 것처럼'
        # 보이지 않도록, 발자국이 계속 걸어가는 막대(아래 가는 선이 파일 개수 진행률)를 쓴다.
        self.progress = PawProgressBar(saved_animal())
        layout.addWidget(self.progress)
        self.summary_label = QLabel("")
        layout.addWidget(self.summary_label)
        self._elapsed = QElapsedTimer()
        self._elapsed_timer = QTimer(self)      # 경과 시간을 1초마다 갱신
        self._elapsed_timer.setInterval(1000)
        self._elapsed_timer.timeout.connect(self._refresh_summary)
        self._summary_base = ""

        brow = QHBoxLayout()
        self.open_dir_btn = QPushButton("출력 폴더 열기")
        self.open_dir_btn.clicked.connect(self._open_output_dir)
        self.open_dir_btn.hide()
        self.start_btn = QPushButton("변환 시작")
        self.start_btn.setDefault(True)
        self.start_btn.clicked.connect(self._start)
        self.cancel_btn = QPushButton("취소")
        self.cancel_btn.clicked.connect(self._cancel_running)
        self.cancel_btn.hide()
        self.close_btn = QPushButton("닫기")
        self.close_btn.clicked.connect(self.reject)
        brow.addWidget(self.open_dir_btn)
        brow.addStretch()
        for b in (self.start_btn, self.cancel_btn, self.close_btn):
            brow.addWidget(b)
        layout.addLayout(brow)

        if initial_paths:
            self._add_paths(initial_paths)
        self._refresh_state()

    # ---------- 목록 조작 ----------
    def _paths(self):
        return [self.list.item(i).data(self._PATH_ROLE) for i in range(self.list.count())]

    def _item_text(self, path, status="wait", msg=""):
        s = self._STATUS_TEXT[status]
        extra = f" — {msg}" if msg and status in ("fail", "skip") else ""
        return f"[{s}] {os.path.basename(path)}{extra}"

    def _add_paths(self, inputs):
        existing = {p.lower() for p in self._paths()}
        added = 0
        for path in collect_hwp_files(inputs, self.recursive_cb.isChecked()):
            if path.lower() in existing:
                continue
            existing.add(path.lower())
            item = QListWidgetItem(self._item_text(path))
            item.setToolTip(path)
            item.setData(self._PATH_ROLE, path)
            self.list.addItem(item)
            self.last_dir = os.path.dirname(path)
            added += 1
        self._refresh_state()
        return added

    def _add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "한글 파일 선택", self.last_dir, "한글 문서 (*.hwp *.hwpx)")
        if paths:
            self._add_paths(sorted(paths, key=lambda p: os.path.basename(p).lower()))

    def _add_folder(self):
        d = QFileDialog.getExistingDirectory(self, "폴더 선택", self.last_dir)
        if d:
            self.last_dir = d
            if not self._add_paths([d]):
                QMessageBox.information(self, "HWP-PDF 변환", "그 폴더에서 hwp/hwpx 파일을 찾지 못했습니다.")

    def _remove_selected(self):
        for item in self.list.selectedItems():
            self.list.takeItem(self.list.row(item))
        self._refresh_state()

    def _move_selected(self, delta):
        rows = sorted(self.list.row(i) for i in self.list.selectedItems())
        if not rows:
            return
        if delta < 0 and rows[0] == 0 or delta > 0 and rows[-1] == self.list.count() - 1:
            return
        for r in (rows if delta < 0 else reversed(rows)):
            it = self.list.takeItem(r)
            self.list.insertItem(r + delta, it)
            it.setSelected(True)
        self._refresh_state()

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls() and not self._running():
            event.acceptProposedAction()

    def dropEvent(self, event):
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.toLocalFile()]
        paths.sort(key=lambda p: os.path.basename(p).lower())
        self._add_paths(paths)
        event.acceptProposedAction()

    def _browse_outdir(self):
        d = QFileDialog.getExistingDirectory(self, "저장할 폴더 선택", self.outdir_edit.text() or self.last_dir)
        if d:
            self.outdir_edit.setText(d)
            self.custom_dir_rb.setChecked(True)

    # ---------- 상태 ----------
    def _running(self):
        return self._worker is not None and self._worker.isRunning()

    def _refresh_state(self):
        running = self._running()
        count = self.list.count()
        has_sel = bool(self.list.selectedItems())
        self.summary_label.setText(
            self.summary_label.text() if (running or self._statuses) else
            (f"{count}개 파일" if count else "추가된 파일이 없습니다"))
        self.start_btn.setEnabled(count > 0 and not running)
        for w in ([self.add_btn, self.add_dir_btn, self.browse_btn, self.same_dir_rb,
                   self.custom_dir_rb, self.list] + self._opt_rows):   # 스위치는 줄 통째로 끈다
            w.setEnabled(not running)
        for w in (self.remove_btn, self.up_btn, self.down_btn):
            w.setEnabled(has_sel and not running)
        self.cancel_btn.setVisible(running)
        self.close_btn.setEnabled(not running)

    # ---------- 변환 ----------
    def _start(self):
        paths = self._paths()
        if not paths:
            return
        outdir = None
        if self.custom_dir_rb.isChecked():
            outdir = self.outdir_edit.text().strip()
            if not outdir:
                QMessageBox.warning(self, "HWP-PDF 변환", "저장할 폴더를 지정해 주세요.")
                return
        self.settings.setValue("hwp_outdir", outdir or "")
        self.settings.setValue("hwp_overwrite", self.overwrite_cb.isChecked())
        self.settings.setValue("hwp_show_window", self.show_cb.isChecked())

        self._merge_after = self.merge_cb.isChecked()
        overwrite = self.overwrite_cb.isChecked()
        jobs, used = [], set()
        try:
            if self._merge_after:
                self._tmpdir = tempfile.mkdtemp(prefix="mongpdf_hwp_")
                overwrite = True
                for i, src in enumerate(paths):
                    stem = os.path.splitext(os.path.basename(src))[0]
                    jobs.append((src, os.path.join(self._tmpdir, f"{i:03d}_{stem}.pdf")))
                self.output_dir = outdir or os.path.dirname(paths[0])
            else:
                if outdir:
                    os.makedirs(outdir, exist_ok=True)
                for src in paths:
                    d = outdir or os.path.dirname(src)
                    dst = os.path.join(d, os.path.splitext(os.path.basename(src))[0] + ".pdf")
                    if outdir:
                        # 서로 다른 폴더의 같은 이름 파일이 한 폴더로 모이면 덮어쓰지 않도록 번호를 붙인다
                        dst = _unique_path(dst, used) if dst.lower() in used else dst
                    used.add(dst.lower())
                    jobs.append((src, dst))
                self.output_dir = outdir or os.path.dirname(paths[0])
        except OSError as e:
            QMessageBox.warning(self, "HWP-PDF 변환", f"저장 폴더를 준비하지 못했습니다.\n{e}")
            return

        self._jobs = jobs
        self._statuses = {}
        self._fatal = None
        for i, p in enumerate(paths):
            self.list.item(i).setText(self._item_text(p))
        self.progress.setRange(0, len(jobs))
        self.progress.setValue(0)
        self.open_dir_btn.hide()
        self._elapsed.start()
        self._set_summary("한글을 실행하는 중...", with_elapsed=True)
        self._worker = HwpConvertWorker(jobs, visible=self.show_cb.isChecked(),
                                        overwrite=overwrite, parent=self)
        self._worker.file_started.connect(self._on_file_started)
        self._worker.file_finished.connect(self._on_file_finished)
        self._worker.fatal.connect(self._on_fatal)
        self._worker.finished.connect(self._on_worker_finished)
        self._worker.start()
        self._refresh_state()

    def _set_summary(self, text: str, with_elapsed: bool = False):
        """안내 문구. with_elapsed면 뒤에 '· 2분 13초 경과'를 붙이고 1초마다 갱신한다."""
        self._summary_base = text
        if with_elapsed:
            if not self._elapsed.isValid():
                self._elapsed.start()
            self._elapsed_timer.start()
        else:
            self._elapsed_timer.stop()
        self._refresh_summary()

    def _refresh_summary(self):
        text = self._summary_base
        if self._elapsed_timer.isActive() and self._elapsed.isValid():
            sec = self._elapsed.elapsed() // 1000
            text += f"   ·   {sec // 60}분 {sec % 60}초 경과" if sec >= 60 else f"   ·   {sec}초 경과"
        self.summary_label.setText(text)

    def _on_file_started(self, i):
        self.list.item(i).setText(self._item_text(self._paths()[i], "run"))
        self._set_summary(f"변환 중... ({i + 1}/{len(self._jobs)})", with_elapsed=True)

    def _on_file_finished(self, i, status, msg):
        self._statuses[i] = (status, msg)
        self.list.item(i).setText(self._item_text(self._paths()[i], status, msg))
        self.progress.setValue(len(self._statuses))

    def _on_fatal(self, msg):
        self._fatal = msg

    def _cancel_running(self):
        if self._worker:
            self._worker.cancel()
            self._set_summary("취소하는 중... (진행 중인 파일이 끝나면 멈춥니다)", with_elapsed=True)
            self.cancel_btn.setEnabled(False)

    def _on_worker_finished(self):
        self._worker.wait()
        self._worker = None
        statuses = [self._statuses.get(i, ("skip", "")) for i in range(len(self._jobs))]
        ok = sum(1 for s, _ in statuses if s == "ok")
        fail = sum(1 for s, _ in statuses if s == "fail")
        skip = sum(1 for s, _ in statuses if s == "skip")
        msg = f"성공 {ok} / 실패 {fail} / 건너뜀 {skip}"
        if self._fatal:
            QMessageBox.warning(self, "HWP-PDF 변환", self._fatal)
            msg = "변환을 시작하지 못했습니다."
        elif self._merge_after and ok:
            merged = self._merge_results([self._jobs[i] for i, (s, _) in enumerate(statuses) if s == "ok"])
            if merged:
                msg += f"  ·  합친 파일: {os.path.basename(merged)}"
                self.output_dir = os.path.dirname(merged)
        if self._tmpdir:
            shutil.rmtree(self._tmpdir, ignore_errors=True)
            self._tmpdir = None
        self._set_summary(msg)   # 끝났으므로 경과 시간 갱신도 멈춤
        self._refresh_state()
        if ok and not self._fatal:
            self.open_dir_btn.show()
            mw = self.parent()
            if hasattr(mw, "show_done_stamp"):
                mw.show_done_stamp("변환 완료")   # 말풍선은 창 모서리가 아니라 메인창 친구 옆에

    def _merge_results(self, ok_jobs):
        """변환에 성공한 임시 PDF들을 목록 순서대로 이어붙여, 사용자가 고른 위치에 저장한다."""
        default = os.path.join(self.output_dir or "", "HWP_병합.pdf")
        target, _ = QFileDialog.getSaveFileName(self, "합친 PDF 저장", default, "PDF Files (*.pdf)")
        if not target:
            QMessageBox.information(self, "HWP-PDF 변환", "합친 파일을 저장하지 않았습니다.")
            return None
        if not target.lower().endswith(".pdf"):
            target += ".pdf"
        out = fitz.open()
        try:
            toc = []
            for src, tmp_pdf in ok_jobs:
                d = fitz.open(tmp_pdf)
                try:
                    toc.append([1, os.path.splitext(os.path.basename(src))[0], len(out) + 1])
                    out.insert_pdf(d)
                finally:
                    d.close()
            if toc:
                out.set_toc(toc)
            out.save(target, garbage=3, deflate=True)
        except Exception as e:
            QMessageBox.warning(self, "HWP-PDF 변환", f"PDF를 합치는 중 문제가 발생했습니다.\n{e}")
            return None
        finally:
            out.close()
        return target

    def _open_output_dir(self):
        if self.output_dir and os.path.isdir(self.output_dir):
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.output_dir))

    def reject(self):
        if self._running():
            self._worker.cancel()
            self._worker.wait()
        super().reject()

    def closeEvent(self, event):
        if self._running():
            self._worker.cancel()
            self._worker.wait()
        super().closeEvent(event)


class ImageExportDialog(QDialog):
    """페이지를 이미지 파일(PNG/JPEG)로 내보낼 때 쓰는 설정 대화상자.
    인쇄 대화상자의 '범위' 구성과 같은 패턴을 그대로 따른다."""

    def __init__(self, parent, total_pages: int, current_page_1indexed: int, has_selection: bool):
        super().__init__(parent)
        self.setWindowTitle("이미지로 내보내기")
        self.total_pages = total_pages

        layout = QVBoxLayout(self)

        # ---- 내보낼 범위 ----
        range_group = QGroupBox("내보낼 범위")
        range_layout = QVBoxLayout(range_group)
        self.range_all_radio = ChoiceCard("모두", compact=True)
        self.range_current_radio = ChoiceCard("현재 페이지", compact=True)
        self.range_selected_radio = ChoiceCard("선택한 페이지", compact=True)
        self.range_custom_radio = ChoiceCard("페이지 지정", compact=True, fit=True)
        self._range_group = QButtonGroup(self)   # 카드는 라디오와 달리 직접 묶어줘야 한다
        self._range_group.setExclusive(True)
        for c in (self.range_all_radio, self.range_current_radio,
                  self.range_selected_radio, self.range_custom_radio):
            self._range_group.addButton(c)
        self.range_all_radio.setChecked(True)
        self.range_selected_radio.setEnabled(has_selection)

        range_layout.addWidget(self.range_all_radio)
        range_layout.addWidget(self.range_current_radio)
        range_layout.addWidget(self.range_selected_radio)

        custom_row = QHBoxLayout()
        custom_row.addWidget(self.range_custom_radio)
        self.range_from_spin = QSpinBox()
        self.range_from_spin.setRange(1, total_pages)
        self.range_from_spin.setValue(1)
        self.range_to_spin = QSpinBox()
        self.range_to_spin.setRange(1, total_pages)
        self.range_to_spin.setValue(total_pages)
        custom_row.addWidget(self.range_from_spin)
        custom_row.addWidget(QLabel("~"))
        custom_row.addWidget(self.range_to_spin)
        custom_row.addStretch()
        range_layout.addLayout(custom_row)
        layout.addWidget(range_group)

        def sync_custom_spin_enabled():
            enabled = self.range_custom_radio.isChecked()
            self.range_from_spin.setEnabled(enabled)
            self.range_to_spin.setEnabled(enabled)
        for rb in (self.range_all_radio, self.range_current_radio,
                   self.range_selected_radio, self.range_custom_radio):
            rb.toggled.connect(sync_custom_spin_enabled)
        sync_custom_spin_enabled()

        # ---- 파일 형식 ----
        format_group = QGroupBox("파일 형식")
        format_layout = QHBoxLayout(format_group)
        self.format_png_radio = ChoiceCard("PNG — 화질 우선", compact=True)
        self.format_jpg_radio = ChoiceCard("JPEG — 용량 우선", compact=True)
        self._format_group = QButtonGroup(self)
        self._format_group.setExclusive(True)
        for c in (self.format_png_radio, self.format_jpg_radio):
            self._format_group.addButton(c)
        self.format_png_radio.setChecked(True)
        format_layout.addWidget(self.format_png_radio)
        format_layout.addWidget(self.format_jpg_radio)
        layout.addWidget(format_group)

        # ---- 해상도 ----
        quality_group = QGroupBox("해상도")
        quality_layout = QHBoxLayout(quality_group)
        self.dpi_combo = QComboBox()
        self.dpi_combo.addItem("72 DPI — 저용량", 72)
        self.dpi_combo.addItem("150 DPI — 일반", 150)
        self.dpi_combo.addItem("300 DPI — 고용량", 300)
        self.dpi_combo.setCurrentIndex(2)
        quality_layout.addWidget(self.dpi_combo)
        quality_layout.addStretch()
        layout.addWidget(quality_group)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("확인")
        buttons.button(QDialogButtonBox.Cancel).setText("취소")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        fit_dialog_height(self)

    def get_page_list(self, current_page_1indexed: int, selected_pages_1indexed):
        """1부터 시작하는 페이지 번호 리스트로, 실제 내보낼 페이지들을 반환."""
        if self.range_all_radio.isChecked():
            return list(range(1, self.total_pages + 1))
        if self.range_current_radio.isChecked():
            return [current_page_1indexed]
        if self.range_selected_radio.isChecked():
            return sorted(selected_pages_1indexed)
        lo = min(self.range_from_spin.value(), self.range_to_spin.value())
        hi = max(self.range_from_spin.value(), self.range_to_spin.value())
        return list(range(lo, hi + 1))

    def get_format(self) -> str:
        return "png" if self.format_png_radio.isChecked() else "jpg"

    def get_dpi(self) -> int:
        return int(self.dpi_combo.currentData())


def sample_background_color(page, rect):
    """가릴 자리 **바로 바깥 테두리**에서 배경색을 뽑는다 (가장 많이 나온 색).

    '여백과 같은 색으로 덮기'를 하려면 그 자리의 종이색을 알아야 하는데, 흰 종이만 있는 게
    아니라 색지·표 배경·음영도 있다. 영역 안쪽은 지울 글자라 쓸 수 없으니 둘레를 본다."""
    try:
        pad = 4
        box = fitz.Rect(rect.x0 - pad, rect.y0 - pad, rect.x1 + pad, rect.y1 + pad) & page.rect
        if box.is_empty:
            return (1.0, 1.0, 1.0)
        pix = page.get_pixmap(clip=box, colorspace=fitz.csRGB, alpha=False)
        w, h, n = pix.width, pix.height, pix.n
        if w < 3 or h < 3:
            return (1.0, 1.0, 1.0)
        data = pix.samples
        counts = {}
        for x in range(w):                      # 위·아래 테두리 한 줄씩
            for y in (0, h - 1):
                o = (y * w + x) * n
                counts[data[o:o + 3]] = counts.get(data[o:o + 3], 0) + 1
        for y in range(h):                      # 좌·우 테두리 한 줄씩
            for x in (0, w - 1):
                o = (y * w + x) * n
                counts[data[o:o + 3]] = counts.get(data[o:o + 3], 0) + 1
        best = max(counts.items(), key=lambda kv: kv[1])[0]
        return (best[0] / 255.0, best[1] / 255.0, best[2] / 255.0)
    except Exception:
        return (1.0, 1.0, 1.0)


def text_style_at(page, rect):
    """그 자리에 원래 쓰여 있던 글자의 크기·색·글꼴 계열을 읽어 온다.
    바꿔 넣을 글자의 기본값으로 써서, 손으로 맞추지 않아도 주변과 비슷해지게 한다.
    반환: {"size", "color"(0~1 rgb), "serif", "mono"} 또는 None."""
    try:
        want = fitz.Rect(rect)
        best = None
        for block in page.get_text("dict").get("blocks", []):
            if block.get("type") != 0:          # 0 = 글자 블록 (1은 그림)
                continue
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    overlap = fitz.Rect(span["bbox"]) & want
                    if overlap.is_empty:
                        continue
                    area = overlap.get_area()
                    if best is None or area > best[0]:
                        best = (area, span)
        if best is None:
            return None
        span = best[1]
        c = int(span.get("color", 0))
        name = (span.get("font") or "").lower()
        return {
            "origin": tuple(span.get("origin", (want.x0, want.y1))),   # 글자가 앉아 있던 기준선
            "size": float(span.get("size", 11.0)),
            "color": ((c >> 16 & 255) / 255.0, (c >> 8 & 255) / 255.0, (c & 255) / 255.0),
            "serif": any(k in name for k in ("batang", "myeongjo", "mincho", "serif",
                                             "times", "roman", "gungsuh", "song", "ming")),
            "mono": any(k in name for k in ("mono", "courier", "gulimche", "dotumche")),
        }
    except Exception:
        return None


def redact_areas(doc, items, fill="auto", text=None, fontname="helv", fontsize=None,
                 text_color=(0, 0, 0)):
    """영역의 내용을 **실제로 지운다** (덮어 가리는 게 아니다).

    PDF의 redaction은 그 자리의 글자·그림을 문서에서 들어내기 때문에, 가린 뒤에 복사하거나
    검색해도 나오지 않는다. 네모만 그려 덮으면 밑에 원문이 그대로 남아 긁어낼 수 있다.

    items: [(page_idx, (x0, y0, x1, y1)), ...]
    fill : "auto"(주변 배경색) / (r,g,b) 0~1 / None(채우지 않고 비움)
    text : 지운 자리에 대신 써 넣을 글자 (없으면 비워 둠)

    주의: 영역에 **조금이라도 걸친 글자는 통째로** 사라진다. 반 글자만 남길 수는 없다."""
    by_page = {}
    for page_idx, box in items:
        if box:
            by_page.setdefault(page_idx, []).append(fitz.Rect(*box))
    for page_idx, rects in by_page.items():
        page = doc[page_idx]
        for r in rects:
            color = sample_background_color(page, r) if fill == "auto" else fill
            kw = {"fill": color}
            if text:
                kw.update(text=text, fontname=fontname, text_color=text_color,
                          fontsize=fontsize or max(6.0, min(r.height * 0.8, 24.0)))
            page.add_redact_annot(r, **kw)
        page.apply_redactions()
    return sum(len(v) for v in by_page.values())


def replace_text_area(doc, items, new_text, fontname, fontsize, color, origin, fill="auto"):
    """선택한 글자를 지우고, **원래 글자가 앉아 있던 기준선에** 새 글자를 써 넣는다.

    redaction의 text 기능을 쓰지 않고 직접 쓰는 이유: 그쪽은 글자를 네모 안에 욱여넣느라
    크기를 멋대로 줄여서(17pt로 지정해도 13pt로 들어간다) 지정한 크기가 지켜지지 않는다.
    지우기와 쓰기를 나누면 글꼴·크기·색이 그대로 반영된다.
    회전된 쪽은 쪽 번호와 같은 방식으로 좌표를 되돌려 찍는다."""
    redact_areas(doc, items, fill=fill)
    page = doc[items[0][0]]
    point = fitz.Point(*origin) * page.derotation_matrix
    page.insert_text(point, new_text, fontname=fontname, fontsize=fontsize,
                     color=color, rotate=page.rotation)


def stamp_page_numbers(doc, page_indexes, position: str, fmt: str,
                       fontname: str, size: float, margin: float, start: int):
    """문서에 쪽 번호를 **실제로 써 넣는다** (page_indexes는 0부터 세는 쪽 번호).

    인쇄할 때 덧씌우는 번호(_draw_page_number_overlay)와 달리 파일에 남는다.
    '1 / 전체'의 분모는 번호가 매겨지는 마지막 번호로 한다 — 2쪽부터 1번으로 시작하면
    분모도 그 기준으로 세어야 "1 / 9"처럼 앞뒤가 맞는다.
    회전된 쪽 주의: 자리는 page.rect(보이는 대로)로 잡되, insert_text는 회전 전 좌표계로
    받으므로 derotation_matrix로 옮겨 주고 글자도 쪽 회전만큼 돌려야 한다. 이 변환을 빼면
    90°/270° 회전된 쪽에서 번호가 엉뚱한 데 찍히거나 종이 밖으로 잘려 나간다."""
    total = start + len(page_indexes) - 1
    for i, pno in enumerate(page_indexes):
        page = doc[pno]
        text = _format_page_number(fmt, start + i, total)
        width = fitz.get_text_length(text, fontname=fontname, fontsize=size)
        r = page.rect
        if position.endswith("_left"):
            x = r.x0 + margin
        elif position.endswith("_right"):
            x = r.x1 - margin - width
        else:
            x = (r.x0 + r.x1 - width) / 2
        y = (r.y0 + margin + size) if position.startswith("top") else (r.y1 - margin)
        point = fitz.Point(x, y) * page.derotation_matrix
        page.insert_text(point, text, fontname=fontname, fontsize=size,
                         rotate=page.rotation, color=(0, 0, 0))


class PageNumberStampDialog(QDialog):
    """[쪽 번호 넣기] 설정 창.

    인쇄 대화상자의 '페이지 번호'는 종이에만 덧씌우고 파일은 그대로 두는데,
    이쪽은 문서에 실제로 써 넣어 저장하면 파일에 남는다."""

    POSITIONS = [("하단 가운데", "bottom_center"), ("하단 오른쪽", "bottom_right"),
                 ("하단 왼쪽", "bottom_left"), ("상단 가운데", "top_center"),
                 ("상단 오른쪽", "top_right"), ("상단 왼쪽", "top_left")]
    FORMATS = [("1", "number"), ("1 / 전체쪽수", "number_total"), ("- 1 -", "dash")]
    # PDF 기본 글꼴(base-14)만 쓴다. 문서에 글꼴을 넣지 않으므로 용량이 늘지 않고,
    # 글꼴을 함께 배포해도 되는지 따질 일도 없다. 서식이 숫자·기호뿐이라 이것으로 충분하다.
    FONTS = [("고딕", "helv"), ("명조", "tiro"), ("고정폭", "cour")]

    def __init__(self, parent, total_pages: int, has_selection: bool, settings):
        super().__init__(parent)
        self.setWindowTitle("쪽 번호 넣기")
        self.setMinimumWidth(410)
        self.total_pages = total_pages
        layout = QVBoxLayout(self)

        # ---- 범위 ----
        range_group = QGroupBox("번호를 넣을 범위")
        range_layout = QVBoxLayout(range_group)
        self.range_all_radio = ChoiceCard("모두", compact=True)
        self.range_current_radio = ChoiceCard("현재 페이지", compact=True)
        self.range_selected_radio = ChoiceCard("선택한 페이지", compact=True)
        self.range_custom_radio = ChoiceCard("페이지 지정", compact=True, fit=True)
        self._range_group = QButtonGroup(self)   # 카드는 라디오와 달리 직접 묶어줘야 한다
        self._range_group.setExclusive(True)
        for c in (self.range_all_radio, self.range_current_radio,
                  self.range_selected_radio, self.range_custom_radio):
            self._range_group.addButton(c)
        self.range_all_radio.setChecked(True)
        self.range_selected_radio.setEnabled(has_selection)
        range_layout.addWidget(self.range_all_radio)
        range_layout.addWidget(self.range_current_radio)
        range_layout.addWidget(self.range_selected_radio)
        custom_row = QHBoxLayout()
        custom_row.addWidget(self.range_custom_radio)
        self.range_from_spin = QSpinBox()
        self.range_from_spin.setRange(1, total_pages)
        self.range_from_spin.setValue(1)
        self.range_to_spin = QSpinBox()
        self.range_to_spin.setRange(1, total_pages)
        self.range_to_spin.setValue(total_pages)
        custom_row.addWidget(self.range_from_spin)
        custom_row.addWidget(QLabel("~"))
        custom_row.addWidget(self.range_to_spin)
        custom_row.addStretch()
        range_layout.addLayout(custom_row)
        layout.addWidget(range_group)

        def sync_custom_spin_enabled():
            on = self.range_custom_radio.isChecked()
            self.range_from_spin.setEnabled(on)
            self.range_to_spin.setEnabled(on)
        for rb in (self.range_all_radio, self.range_current_radio,
                   self.range_selected_radio, self.range_custom_radio):
            rb.toggled.connect(sync_custom_spin_enabled)
        sync_custom_spin_enabled()

        # ---- 모양 ----
        look_group = QGroupBox("모양")
        look = QGridLayout(look_group)
        look.setHorizontalSpacing(8)
        look.setVerticalSpacing(6)

        def combo(items, saved_key, default):
            box = QComboBox()
            for label, code in items:
                box.addItem(label, code)
            want = settings.value(saved_key, default) if settings else default
            idx = next((i for i, (_, c) in enumerate(items) if c == want), 0)
            box.setCurrentIndex(idx)
            return box

        self.position_combo = combo(self.POSITIONS, "stamp_position", "bottom_center")
        self.format_combo = combo(self.FORMATS, "stamp_format", "number")
        self.font_combo = combo(self.FONTS, "stamp_font", "helv")
        self.size_spin = QSpinBox()
        self.size_spin.setRange(6, 48)
        self.size_spin.setSuffix(" pt")
        self.size_spin.setValue(int(settings.value("stamp_size", 11, type=int)) if settings else 11)
        self.margin_spin = QSpinBox()
        self.margin_spin.setRange(0, 100)
        self.margin_spin.setSuffix(" pt")
        self.margin_spin.setValue(int(settings.value("stamp_margin", 24, type=int)) if settings else 24)
        self.start_spin = QSpinBox()
        self.start_spin.setRange(1, 99999)
        self.start_spin.setValue(1)

        for row, (label, widget) in enumerate((
                ("위치", self.position_combo), ("서식", self.format_combo),
                ("글꼴", self.font_combo), ("글자 크기", self.size_spin),
                ("가장자리 여백", self.margin_spin), ("시작 번호", self.start_spin))):
            look.addWidget(QLabel(label), row, 0)
            look.addWidget(widget, row, 1)
        look.setColumnStretch(2, 1)
        layout.addWidget(look_group)

        note = QLabel("표지를 빼고 2쪽부터 1번을 매기려면, 범위를 2쪽부터로 지정하고 시작 번호를 1로 두세요.\n"
                      "이미 번호가 있는 문서에 넣으면 겹칩니다. 실행취소(Ctrl+Z)로 되돌릴 수 있습니다.")
        note.setWordWrap(True)
        note.setStyleSheet(f"color: {THEME['dim']}; font-size: 11px;")
        note.setContentsMargins(6, 0, 6, 0)
        layout.addWidget(note)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("확인")
        buttons.button(QDialogButtonBox.Cancel).setText("취소")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        fit_dialog_height(self)

    def get_page_list(self, current_page_1indexed: int, selected_pages_1indexed):
        if self.range_all_radio.isChecked():
            return list(range(1, self.total_pages + 1))
        if self.range_current_radio.isChecked():
            return [current_page_1indexed]
        if self.range_selected_radio.isChecked():
            return sorted(selected_pages_1indexed)
        lo = min(self.range_from_spin.value(), self.range_to_spin.value())
        hi = max(self.range_from_spin.value(), self.range_to_spin.value())
        return list(range(lo, hi + 1))

    def position(self):
        return self.position_combo.currentData()

    def number_format(self):
        return self.format_combo.currentData()

    def fontname(self):
        return self.font_combo.currentData()

    def font_size(self):
        return float(self.size_spin.value())

    def margin(self):
        return float(self.margin_spin.value())

    def start_number(self):
        return int(self.start_spin.value())

    def remember(self, settings):
        if not settings:
            return
        settings.setValue("stamp_position", self.position())
        settings.setValue("stamp_format", self.number_format())
        settings.setValue("stamp_font", self.fontname())
        settings.setValue("stamp_size", self.size_spin.value())
        settings.setValue("stamp_margin", self.margin_spin.value())


def format_bytes(n: float) -> str:
    """바이트 수를 사람이 읽기 좋은 크기로."""
    if n < 1024:
        return f"{int(n)} B"
    for unit in ("KB", "MB", "GB"):
        n /= 1024.0
        if n < 1024 or unit == "GB":
            return f"{n:,.1f} {unit}"
    return f"{n:,.1f} GB"


class ReplaceTextDialog(QDialog):
    """[글자 바꾸기] 창 — 새 글자와 글꼴·크기·색을 정한다.

    원래 글자에서 읽어낸 크기·색·글꼴 계열을 기본값으로 채워 두므로, 손대지 않아도
    주변과 어느 정도 맞는다. 다만 PDF 기본 글꼴만 쓰므로 원래 글꼴 그대로는 되지 않는다."""

    # 문서에 글꼴 파일을 넣지 않는 PDF 기본 글꼴만 쓴다 (용량도 안 늘고 배포 조건도 따질 일이 없다)
    FONTS = [("고딕", "helv"), ("명조", "tiro"), ("고정폭", "cour"), ("한국어 (돋움)", "korea")]
    # 미리보기용 화면 글꼴 (PDF 글꼴과 생김새가 똑같지는 않고 느낌만 보여 준다)
    PREVIEW_FAMILY = {"helv": "Arial", "tiro": "Times New Roman", "cour": "Courier New", "korea": "돋움"}

    def __init__(self, parent, original_text: str, style: dict = None):
        super().__init__(parent)
        self.setWindowTitle("글자 바꾸기")
        self.setMinimumWidth(430)
        style = style or {}
        self._color = QColor.fromRgbF(*style.get("color", (0.0, 0.0, 0.0)))

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)

        layout.addWidget(QLabel("새 글자"))
        self.text_edit = QLineEdit(original_text)
        self.text_edit.selectAll()
        layout.addWidget(self.text_edit)

        form = QGridLayout()
        form.setHorizontalSpacing(8)
        form.setVerticalSpacing(8)

        self.font_combo = QComboBox()
        for label, code in self.FONTS:
            self.font_combo.addItem(label, code)
        # 원래 글꼴이 명조 계열이면 명조로, 고정폭이면 고정폭으로 맞춰 둔다
        want = "cour" if style.get("mono") else ("tiro" if style.get("serif") else "helv")
        if any(ord(ch) > 0x2000 for ch in original_text):
            want = "korea"
        self.font_combo.setCurrentIndex(next(i for i, (_l, c) in enumerate(self.FONTS) if c == want))

        self.size_spin = QDoubleSpinBox()
        self.size_spin.setRange(4.0, 96.0)
        self.size_spin.setDecimals(1)
        self.size_spin.setSingleStep(0.5)
        self.size_spin.setSuffix(" pt")
        self.size_spin.setValue(round(float(style.get("size", 11.0)), 1))

        self.color_button = QPushButton()
        self.color_button.setCursor(Qt.PointingHandCursor)
        self.color_button.clicked.connect(self._pick_color)

        for row, (label, widget) in enumerate((("글꼴", self.font_combo),
                                               ("크기", self.size_spin),
                                               ("색", self.color_button))):
            form.addWidget(QLabel(label), row, 0)
            form.addWidget(widget, row, 1)
        form.setColumnStretch(1, 1)
        layout.addLayout(form)

        self.preview = QLabel()
        self.preview.setMinimumHeight(52)
        self.preview.setAlignment(Qt.AlignCenter)
        self.preview.setFrameShape(QFrame.StyledPanel)
        layout.addWidget(self.preview)

        hint = QLabel("한글이 들어가면 한국어 글꼴로 자동 전환됩니다.\n"
                      "원래 글꼴을 그대로 쓰지는 못해서 주변 글자와 조금 다르게 보일 수 있습니다.")
        hint.setWordWrap(True)
        hint.setStyleSheet(f"color: {THEME['dim']}; font-size: 11px;")
        hint.setContentsMargins(6, 0, 6, 0)
        layout.addWidget(hint)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("확인")
        buttons.button(QDialogButtonBox.Cancel).setText("취소")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        for signal in (self.text_edit.textChanged, self.size_spin.valueChanged,
                       self.font_combo.currentIndexChanged):
            signal.connect(self._refresh_preview)
        self._refresh_preview()
        fit_dialog_height(self)

    def _pick_color(self):
        picked = QColorDialog.getColor(self._color, self, "글자 색")
        if picked.isValid():
            self._color = picked
            self._refresh_preview()

    def _refresh_preview(self):
        self.color_button.setStyleSheet(
            f"background-color: {self._color.name()}; border: 1px solid {THEME['line']};"
            f" border-radius: 6px; min-height: 24px;")
        f = QFont(self.PREVIEW_FAMILY.get(self.fontname(), "Arial"))
        f.setPointSizeF(max(6.0, min(self.font_size(), 28.0)))
        self.preview.setFont(f)
        self.preview.setStyleSheet(f"color: {self._color.name()};")
        self.preview.setText(self.new_text() or "미리보기")

    def new_text(self) -> str:
        return self.text_edit.text()

    def fontname(self) -> str:
        """한글이 섞이면 PDF 기본 글꼴로는 못 쓰므로 한국어 글꼴로 돌린다."""
        chosen = self.font_combo.currentData()
        if chosen != "korea" and any(ord(ch) > 0x2000 for ch in self.new_text()):
            return "korea"
        return chosen

    def font_size(self) -> float:
        return float(self.size_spin.value())

    def text_color(self):
        return (self._color.redF(), self._color.greenF(), self._color.blueF())


class CompressDialog(QDialog):
    """[PDF 용량 줄이기] 옵션 창.

    용량을 줄이는 길은 크게 둘이다.
      1) 그림을 더 낮은 해상도·품질로 다시 저장 — 스캔 문서나 사진이 많으면 효과가 가장 크다
      2) 군더더기 정리 — 안 쓰는 객체 삭제, 같은 내용 합치기, 글꼴에서 안 쓰는 글자 빼기
    글이 대부분인 문서(한글에서 변환한 PDF 등)는 1)로는 거의 줄지 않고 2)의 글꼴 줄이기가 크게 듣는다."""

    # (보이는 이름, 목표 DPI, JPEG 품질) — DPI가 0이면 그림을 건드리지 않는다
    IMAGE_PRESETS = [
        ("원본 유지", 0, 0),
        ("200 DPI / 품질 85%", 200, 85),
        ("150 DPI / 품질 70%", 150, 70),
        ("110 DPI / 품질 50%", 110, 50),
    ]

    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("PDF 용량 줄이기")
        self.setMinimumWidth(430)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(12)

        # ---- 그림 품질 ----
        img_group = QGroupBox("그림 품질")
        img_layout = QVBoxLayout(img_group)
        img_layout.setContentsMargins(12, 10, 12, 12)
        img_layout.setSpacing(6)
        self.image_cards = []
        self._image_group = QButtonGroup(self)
        self._image_group.setExclusive(True)
        for i, (label, _dpi, _q) in enumerate(self.IMAGE_PRESETS):
            card = ChoiceCard(label)
            self._image_group.addButton(card, i)
            img_layout.addWidget(card)
            self.image_cards.append(card)
        self.image_cards[2].setChecked(True)          # 기본: 150 DPI / 품질 70%
        layout.addWidget(img_group)
        # 줄바꿈 설명은 묶음칸 '밖'에 둔다 — 안에 넣으면 묶음칸이 제 높이를 못 재서 글이 잘린다
        hint = QLabel("설정보다 해상도가 높은 그림만 줄입니다. 원래 작은 그림은 그대로 둡니다.")
        hint.setWordWrap(True)
        hint.setStyleSheet(f"color: {THEME['dim']}; font-size: 11px;")
        hint.setContentsMargins(6, 0, 6, 0)
        layout.addWidget(hint)

        # ---- 군더더기 정리 ----
        tidy_group = QGroupBox("정리")
        tidy_layout = QVBoxLayout(tidy_group)
        tidy_layout.setContentsMargins(12, 10, 12, 10)
        tidy_layout.setSpacing(2)
        switches = []
        for text, on, tip in (
                ("사용하지 않는 객체 삭제", True, ""),
                ("같은 내용 합치기", True, ""),
                ("내용 다시 압축", True, ""),
                ("글꼴 줄이기 — 쓰인 글자만 남김", True, "글자 위주 문서에서 가장 크게 줄어듭니다"),
                ("문서 구조 정리", False, "일부 뷰어에서의 호환성이 좋아지지만 시간이 더 걸립니다")):
            row, sw = switch_row(text, on, tip)
            tidy_layout.addWidget(row)
            switches.append(sw)
        (self.unused_check, self.dedup_check, self.deflate_check,
         self.fonts_check, self.clean_check) = switches
        layout.addWidget(tidy_group)

        note = QLabel("원본 파일과 지금 열려 있는 문서는 그대로 둡니다. 결과는 새 파일로 저장합니다.")
        note.setWordWrap(True)
        note.setStyleSheet(f"color: {THEME['dim']}; font-size: 11px;")
        note.setContentsMargins(6, 0, 6, 0)
        layout.addWidget(note)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("확인")
        buttons.button(QDialogButtonBox.Cancel).setText("취소")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        fit_dialog_height(self)

    def image_setting(self):
        """(목표 DPI, JPEG 품질). DPI가 0이면 그림은 그대로 둔다."""
        for card, (_label, dpi, q) in zip(self.image_cards, self.IMAGE_PRESETS):
            if card.isChecked():
                return dpi, q
        return 0, 0

    def subset_fonts_on(self) -> bool:
        return self.fonts_check.isChecked()

    def save_args(self) -> dict:
        """PyMuPDF save()에 넘길 정리 옵션.
        garbage 단계는 누적이라, '같은 내용 합치기'를 켜면 안 쓰는 객체 삭제까지 자동으로 포함된다."""
        if self.dedup_check.isChecked():
            garbage = 4
        elif self.unused_check.isChecked():
            garbage = 1
        else:
            garbage = 0
        return {"garbage": garbage,
                "deflate": self.deflate_check.isChecked(),
                "clean": self.clean_check.isChecked()}


class DoneStamp(QWidget):
    """작업이 끝났을 때 친구가 말하듯 말풍선으로 '저장 완료' + 문장 끝에 작은 발도장을 보여주고 사라진다.
    말풍선 꼬리는 오른쪽 아래(친구 쪽)를 가리킨다. (부모 창 위에 떠 있는 투명한 작은 위젯, 클릭은 통과)"""
    TOTAL_MS = 2200
    PAW = 15
    TAIL = 9

    def __init__(self, parent):
        super().__init__(parent)
        self.setAttribute(Qt.WA_TransparentForMouseEvents)
        self._text = ""
        self._paw = QPixmap()
        self._font = QFont(self.font())
        self._clock = QElapsedTimer()
        self._timer = QTimer(self)
        self._timer.setInterval(16)
        self._timer.timeout.connect(self._tick)
        self.hide()

    def stamp(self, text: str, key: str, anchor: QPoint):
        """anchor: 부모 좌표에서 말풍선 꼬리 끝이 올 위치 (친구 머리 왼쪽 위쯤)."""
        pm = animal_pixmap(key, "paw")
        self._paw = QPixmap() if pm.isNull() else pm.scaled(self.PAW * 2, self.PAW * 2, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        self._text = text
        f = QFont(self.font())
        f.setBold(True)
        f.setPixelSize(13)
        self._font = f
        tw = QFontMetrics(f).horizontalAdvance(text)
        self._bw = tw + 14 + 4 + self.PAW + 14          # 좌우 여백 + 글자 + 간격 + 발도장
        self._bh = 30
        w, h = self._bw + 2, self._bh + self.TAIL + 2
        self.resize(w, h)
        self.move(anchor.x() - w + 4, anchor.y() - h)
        self._clock.start()
        self.show()
        self.raise_()
        self._timer.start()

    def _tick(self):
        if self._clock.elapsed() >= self.TOTAL_MS:
            self._timer.stop()
            self.hide()
            return
        self.update()

    def paintEvent(self, e):
        T = THEME
        ms = self._clock.elapsed()
        t = ms / self.TOTAL_MS
        (op,) = _keyframes(t, [(0, 0), (0.07, 1), (0.82, 1), (1, 0)])
        (sc,) = _keyframes(t, [(0, 0.6), (0.10, 1.06), (0.16, 1), (1, 1)])
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        p.setOpacity(op)
        # 꼬리 끝(오른쪽 아래)을 기준으로 톡 튀어나오듯 커짐
        p.translate(self.width() - 4, self.height() - 1)
        p.scale(sc, sc)
        p.translate(-(self.width() - 4), -(self.height() - 1))
        bw, bh = self._bw, self._bh
        path = QPainterPath()
        path.addRoundedRect(QRectF(1, 1, bw, bh), 12, 12)
        tail = QPainterPath()
        tail.moveTo(bw - 26, bh - 1)
        tail.lineTo(self.width() - 4, self.height() - 1)
        tail.lineTo(bw - 12, bh - 4)
        tail.closeSubpath()
        path = path.united(tail)
        p.setPen(QPen(QColor(T["line"]), 1.2))
        p.setBrush(QColor(T["panel"]))
        p.drawPath(path)
        p.setFont(self._font)
        p.setPen(QColor(T["text"]))
        tw = QFontMetrics(self._font).horizontalAdvance(self._text)
        p.drawText(QRectF(15, 1, tw + 2, bh), Qt.AlignVCenter | Qt.AlignLeft, self._text)
        # 문장 끝의 작은 발도장 (찍히는 순간 살짝 커졌다가 제자리, 조금 기울여서)
        if not self._paw.isNull():
            (ps,) = _keyframes(t, [(0, 0), (0.14, 0), (0.20, 1.35), (0.28, 1), (1, 1)])
            if ps > 0.01:
                p.save()
                p.translate(15 + tw + 4 + self.PAW / 2, 1 + bh / 2 + 1)
                p.rotate(-14)
                k = ps * self.PAW / self._paw.width()
                p.scale(k, k)
                p.drawPixmap(QPointF(-self._paw.width() / 2, -self._paw.height() / 2), self._paw)
                p.restore()
        p.end()


class DropHint(QWidget):
    """PDF/한글 파일을 창 위로 끌고 왔을 때: 옅은 바탕 + 점선 테두리 (빈 화면 가운데 친구는 그대로)."""

    def __init__(self, parent):
        super().__init__(parent)
        self.setAttribute(Qt.WA_TransparentForMouseEvents)
        self._paw = QPixmap()
        self._key = None
        self._op = 0.0
        self._anim = QPropertyAnimation(self, b"hintOpacity", self)
        self._anim.setDuration(180)
        self._anim.finished.connect(lambda: self.hide() if self._op <= 0.01 else None)
        self.hide()

    def _get_op(self):
        return self._op

    def _set_op(self, v):
        self._op = v
        self.update()

    hintOpacity = pyqtProperty(float, _get_op, _set_op)

    def show_for(self, key: str):
        if key != self._key:
            pm = animal_pixmap(key, "paw")
            self._paw = QPixmap() if pm.isNull() else pm.scaled(150, 150, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            self._key = key
        self.setGeometry(self.parentWidget().rect())
        self.show()
        self.raise_()
        self._anim.stop()
        self._anim.setStartValue(self._op)
        self._anim.setEndValue(1.0)
        self._anim.start()

    def hide_soft(self):
        if self.isHidden():
            return
        self._anim.stop()
        self._anim.setStartValue(self._op)
        self._anim.setEndValue(0.0)
        self._anim.start()

    def paintEvent(self, e):
        T = THEME
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setOpacity(self._op)
        r = QRectF(self.rect()).adjusted(12, 12, -12, -12)
        bg = _qcolor_rgba(T["selBg"]) if T["selBg"].startswith("rgba") else QColor(T["selBg"])
        bg.setAlpha(min(bg.alpha(), 50))          # 가운데 친구가 그대로 잘 보이게 아주 옅게
        p.setBrush(bg)
        p.setPen(QPen(QColor(T["sel"]), 2, Qt.DashLine))
        p.drawRoundedRect(r, 12, 12)
        p.end()

def _qcolor_rgba(css: str) -> QColor:
    """'rgba(r, g, b, a)' (a는 0~255 정수) → QColor"""
    nums = [int(float(x)) for x in css[css.index("(") + 1:css.index(")")].split(",")]
    return QColor(*nums[:4])


class ChoiceCard(QAbstractButton):
    """고르면 테마 색이 차는 둥근 카드형 선택 버튼 (네모 라디오 대신).
    스타일시트 대신 직접 그린다 — 테마를 바꿔도 바로 따라오고, 모서리 둥글기도 마음대로다."""

    def __init__(self, text: str, parent=None, compact: bool = False, fit: bool = False):
        """compact=True면 줄 높이를 낮춘다 (고를 거리가 많은 창용).
        fit=True면 글자 길이만큼만 차지한다 (한 줄에 둘셋 나란히 놓을 때)."""
        super().__init__(parent)
        self.setCheckable(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setText(text)
        self._compact = compact
        self.setMinimumHeight(30 if compact else 38)
        self.setSizePolicy(QSizePolicy.Preferred if fit else QSizePolicy.Expanding,
                           QSizePolicy.Fixed)

    def sizeHint(self):
        w = self.fontMetrics().width(self.text()) + 52
        return QSize(w, self.minimumHeight())

    def paintEvent(self, e):
        T = THEME
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        on = self.isChecked()
        hover = self.underMouse()
        r = 9 if self._compact else 10
        body = QRectF(1.0, 1.0, self.width() - 2, self.height() - 2)
        p.setPen(QPen(QColor(T["sel"] if on else T["line"]), 2 if on else 1))
        # selBg는 "rgba(...)" 문자열이라 QColor로 바로 못 만든다 (그대로 넣으면 검은색이 된다)
        p.setBrush(_qcolor_rgba(T["selBg"]) if on else QColor(T["hover"] if hover else T["panel"]))
        p.drawRoundedRect(body, r, r)
        # 왼쪽 동그라미 표시 (고른 것만 가운데가 찬다)
        cx = 17 if self._compact else 20
        cy = self.height() / 2
        p.setPen(QPen(QColor(T["sel"] if on else T["line"]), 2))
        p.setBrush(Qt.NoBrush)
        p.drawEllipse(QPointF(cx, cy), 6.5 if self._compact else 7, 6.5 if self._compact else 7)
        if on:
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(T["sel"]))
            p.drawEllipse(QPointF(cx, cy), 3.4 if self._compact else 3.6, 3.4 if self._compact else 3.6)
        p.setPen(QColor(T["text"] if self.isEnabled() else T["disabled_text"]))
        f = p.font()
        f.setBold(on)
        p.setFont(f)
        x = cx + 15
        p.drawText(QRectF(x, 0, self.width() - x - 8, self.height()),
                   Qt.AlignVCenter | Qt.AlignLeft, self.text())
        p.end()

    def enterEvent(self, e):
        self.update()

    def leaveEvent(self, e):
        self.update()


def fit_dialog_height(dlg):
    """줄바꿈(word wrap) 라벨이 든 창은 adjustSize()만으로는 아래가 잘린다.
    라벨 높이는 '폭이 정해진 뒤에야' 정해지는데 adjustSize()는 그 전에 재기 때문이다.
    폭을 확정한 다음 그 폭에서의 높이를 다시 물어 창을 늘린다."""
    lay = dlg.layout()
    if lay is None:
        return
    dlg.adjustSize()
    lay.activate()
    if lay.hasHeightForWidth():
        need = lay.heightForWidth(dlg.width())
        if need > dlg.height():
            dlg.resize(dlg.width(), need)


def switch_row(text: str, checked: bool, tip: str = "", sub: str = ""):
    """[스위치 설명 글] 한 줄. 반환: (줄 위젯, SwitchButton).

    스위치를 글 왼쪽에 둔다 — 오른쪽 끝으로 밀어 두면 글과 스위치가 멀어져
    어느 줄의 스위치인지 눈이 한 번 더 왕복해야 한다.
    sub를 주면 설명 글 아래에 작고 흐린 한 줄이 붙는다 (괄호 부연 대신)."""
    row = QWidget()
    lay = QHBoxLayout(row)
    lay.setContentsMargins(1, 3, 4, 3)   # 왼쪽 여백은 카드(ChoiceCard)와 줄을 맞춘다
    lay.setSpacing(10)
    sw = SwitchButton(checked)
    lay.addWidget(sw, 0, Qt.AlignTop if sub else Qt.AlignVCenter)
    texts = QVBoxLayout()
    texts.setContentsMargins(0, 0, 0, 0)
    texts.setSpacing(1)
    label = QLabel(text)
    texts.addWidget(label)
    if sub:
        note = QLabel(sub)
        note.setStyleSheet(f"color: {THEME['dim']}; font-size: 11px;")
        note.setWordWrap(True)
        texts.addWidget(note)
    lay.addLayout(texts, 1)
    if tip:
        row.setToolTip(tip)
        label.setToolTip(tip)
    # 글자를 눌러도 스위치가 토글되게 (손가락 끝이 스위치에 정확히 닿지 않아도 되도록)
    label.setCursor(Qt.PointingHandCursor)
    label.mousePressEvent = lambda e, s=sw: s.toggle()
    return row, sw


class SwitchButton(QAbstractButton):
    """켜고 끄는 둥근 스위치 (켜지면 테마 포인트 색, 동그라미가 오른쪽으로)."""

    def __init__(self, checked=False, parent=None):
        super().__init__(parent)
        self.setCheckable(True)
        self.setChecked(checked)
        self.setCursor(Qt.PointingHandCursor)
        self.setFixedSize(40, 22)

    def paintEvent(self, e):
        T = THEME
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        on = self.isChecked()
        p.setPen(QPen(QColor(T["sel"] if on else T["line"]), 1))
        p.setBrush(QColor(T["sel"] if on else T["bg2"]))   # 켜짐은 포인트색으로 또렷하게
        p.drawRoundedRect(QRectF(0.5, 0.5, self.width() - 1, self.height() - 1), 11, 11)
        d = self.height() - 6
        x = self.width() - d - 3 if on else 3
        p.setPen(Qt.NoPen)
        p.setBrush(QColor("#ffffff"))
        p.drawEllipse(QRectF(x, 3, d, d))
        p.end()


class ThemeDialog(QDialog):
    """메뉴 > 테마: 위쪽에서 동물 캐릭터, 아래쪽에서 색상 테마를 고른다. 누르는 즉시 적용된다."""

    def __init__(self, main_win):
        super().__init__(main_win)
        self.main_win = main_win
        self.setWindowTitle("테마")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 16, 18, 14)
        lay.setSpacing(10)

        head = QHBoxLayout()
        head.addWidget(self._heading("Friends"))
        head.addStretch(1)
        self.widget_switch = SwitchButton(main_win.friend_widget_on)
        self.widget_switch.toggled.connect(main_win.set_friend_widget)
        self._widget_lbl = QLabel("Widget")
        head.addWidget(self.widget_switch)   # 스위치를 글 왼쪽에 (switch_row와 같은 차례)
        head.addSpacing(6)
        head.addWidget(self._widget_lbl)
        lay.addLayout(head)
        grid = QGridLayout()
        grid.setSpacing(8)
        self.animal_group = QButtonGroup(self)
        self.animal_btns = {}
        for i, (key, label) in enumerate(ANIMALS):
            b = QToolButton()
            b.setAccessibleName(label)   # 화면에는 그림만 (이름은 화면 낭독기용)
            b.setToolButtonStyle(Qt.ToolButtonIconOnly)
            b.setCheckable(True)
            b.setFixedSize(104, 110)
            pix = animal_pixmap(key, "body")
            if not pix.isNull():
                b.setIcon(QIcon(pix))
                b.setIconSize(pix.size().scaled(90, 90, Qt.KeepAspectRatio))
            else:
                b.setText(label)
            b.setChecked(key == main_win.animal_key)
            b.clicked.connect(lambda _=False, k=key: self._pick_animal(k))
            self.animal_group.addButton(b)
            self.animal_btns[key] = b
            grid.addWidget(b, i // 6, i % 6)
        lay.addLayout(grid)

        lay.addSpacing(6)
        lay.addWidget(self._heading("Color Theme"))
        row = QHBoxLayout()
        row.setSpacing(8)
        self.color_group = QButtonGroup(self)
        self.color_btns = {}
        for key in THEME_ORDER:
            b = QToolButton()
            b.setCheckable(True)
            b.setFixedSize(112, 58)
            # 버튼 안: 테마 이름 + 그 아래 테마 포인트 색의 둥근 막대 (클릭은 버튼이 받도록 통과)
            inner = QVBoxLayout(b)
            inner.setContentsMargins(10, 8, 10, 10)
            inner.setSpacing(7)
            name = QLabel(THEMES[key]["label"])
            name.setAlignment(Qt.AlignCenter)
            name.setAttribute(Qt.WA_TransparentForMouseEvents)
            name.setStyleSheet("background: transparent; border: none; font-size: 12px;")
            pill = QWidget()
            pill.setFixedHeight(8)
            pill.setAttribute(Qt.WA_TransparentForMouseEvents)
            pill.setStyleSheet(f"background-color: {THEMES[key]['acc']}; border: none; border-radius: 4px;")
            inner.addWidget(name)
            inner.addWidget(pill)
            b.setChecked(key == THEME_KEY)
            b.clicked.connect(lambda _=False, k=key: self._pick_color(k))
            self.color_group.addButton(b)
            self.color_btns[key] = b
            row.addWidget(b)
        lay.addLayout(row)

        btns = QDialogButtonBox(QDialogButtonBox.Close)
        btns.rejected.connect(self.reject)
        btns.button(QDialogButtonBox.Close).setText("닫기")
        lay.addWidget(btns)
        self._restyle()

    def _heading(self, text):
        lbl = QLabel(text)
        lbl.setStyleSheet("font-weight: bold; font-size: 13px;")
        return lbl

    def _pick_animal(self, key):
        self.main_win.change_animal(key)

    def _pick_color(self, key):
        self.main_win.change_theme(key)
        self._restyle()

    def _restyle(self):
        T = THEME
        self._widget_lbl.setStyleSheet(f"color: {T['dim']}; font-size: 12px;")
        self.widget_switch.update()
        sel_css = f"QPushButton:checked {{ border: 2px solid {T['sel']}; background-color: {T['selBg']}; }}"
        for b in self.animal_btns.values():
            b.setStyleSheet(f"""
                QToolButton {{ color: {T['text']}; background-color: {T['panel']}; border: 1px solid {T['line']};
                               border-radius: 10px; padding: 4px; font-size: 12px; }}
                QToolButton:hover {{ background-color: {T['hover']}; }}
            """ + sel_css.replace("QPushButton", "QToolButton"))
        for b in self.color_btns.values():
            b.setStyleSheet(f"""
                QToolButton {{ color: {T['text']}; background-color: {T['panel']}; font-size: 12px;
                               border: 1px solid {T['line']}; border-radius: 10px; padding: 4px 2px; }}
                QToolButton:hover {{ background-color: {T['hover']}; }}
                QToolButton:checked {{ border: 2px solid {T['sel']}; background-color: {T['selBg']}; }}
            """)


# 화면 가운데에 떠서 한동안 머무는 '작업창'들. 이 창이 떠 있는 동안에는 빈 화면 가운데의 친구를
# 숨기고 오른쪽 아래 위젯으로 대신한다 (창에 가려 안 보이는 데다, 말풍선도 창 모서리에 걸리므로).
# 저장 확인 같은 짧은 알림창은 넣지 않는다 — 친구가 자주 깜빡 옮겨 다니게 된다.
WORK_DIALOGS = (HwpToPdfDialog, MergeDialog, ImageExportDialog, PrintOptionsDialog,
                CompressDialog, PageNumberStampDialog)


class PDFClickPrinter(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.animal_key = saved_animal()
        self._apply_animal_icon()
        self.doc = None
        self.current_page = 0
        self._row_anchor = 0  # 여러 페이지가 나열될 때 줄의 시작 페이지(클릭 선택과 별개로 유지)
        self._page_regions = []  # 렌더링된 각 페이지의 클릭 판정 영역 [(page_idx, x_start, width), ...]
        self._pre_wide_mode = "single"  # Wide로 전환하기 직전의 모드 (ESC로 돌아갈 곳)
        self._pre_wide_geometry = None  # Wide로 전환하기 전의 창 크기/위치
        self._wide_target_geometry = None  # Wide 모드로 리사이즈할 때 스스로 지정한 목표 지오메트리
        self._bookmark_saved_width = ThumbnailPanel.preferred_width(2)  # 북마크/페이지 패널을 껐다가 다시 켤 때 복원할 폭
        self._mode_geometry = {"single": None, "two": None}  # 모드별로 마지막 창 크기/위치 기억
        self._kb_target = "doc"  # 방향키로 선택을 옮길 대상: 마지막으로 클릭한 곳 ("doc" 문서 뷰 / "thumb" 페이지뷰)
        self.selected_pages = set()  # Two/Wide에서 클릭으로 선택되기 전까지는 빈 집합 (테두리 없음, Enter 무반응)
        self._suppress_auto_switch = False  # 문서 로딩 직후 잠깐 자동전환 검사를 쉬게 하는 플래그
        self._page_clipboard = None  # 복사/잘라내기한 페이지들을 담아두는 임시 fitz 문서
        self._clipboard_mode = None  # "copy" 또는 "cut" — 상태 표시용
        self.current_file_path = None  # 현재 열려 있는 PDF의 실제 경로 (저장 시 사용)
        self._default_save_path = None  # 아직 저장 안 된 새 문서(예: 병합본)가 저장 창에서 제안할 기본 경로
        # 암호로 보호된 PDF를 열었을 때, 저장할 때 그 보호를 그대로 유지하기 위한 정보
        self._doc_was_encrypted = False   # 연 파일이 원래 암호로 보호돼 있었는지
        self._doc_password = None         # 열 때 입력받은 암호 (실행취소 후 다시 걸 때 사용)
        self._doc_permissions = None      # 원본의 권한 설정(인쇄 허용 등)
        self._last_open_password = None   # _open_pdf_prompting_password가 방금 받은 암호를 전달하는 통로
        self._last_open_encrypted = False  # 방금 연 파일이 암호로 보호돼 있었는지
        self._dirty = False  # 마지막 저장 이후 편집이 있었는지
        self._undo_stack = []  # 편집 전 문서 스냅샷(bytes)들의 스택
        self._redo_stack = []
        self._undo_limit = 30  # 메모리 보호를 위해 되돌리기 기록은 30단계까지만 보관
        self._undo_bytes_limit = 300 * 1024 * 1024  # 그리고 전체 합이 이 용량을 넘지 않도록 함께 제한
        self._word_cache = {}  # page_idx -> [(x0,y0,x1,y1,text,block_no,line_no), ...] (PDF pt 좌표, 텍스트 선택용)
        self._word_cache_limit = 40  # 최근 본 페이지 위주로만 캐시(대용량 문서에서 메모리 무한 증가 방지)
        self._link_cache = {}  # page_idx -> [((x0,y0,x1,y1), kind, target), ...] (PDF pt 좌표)
        self._link_regions_px = []  # 지금 화면에 그려진 링크 영역 [(QRectF, kind, target, page_idx), ...]

        # ---- 텍스트 검색 ----
        self._search_query = ""
        self._search_page_idx = -1
        self._search_match_idx = -1
        self._current_search_match = None  # (page_idx, fitz.Rect) 또는 None

        self.setAcceptDrops(True)  # 창 위로 PDF 파일을 끌어다 놓으면 열리도록
        self.zoom = MIN_ZOOM

        # 마지막으로 사용한 모드/창 크기/위치 기억 (레지스트리 HKCU\Software\MongPDFEditor 에 저장됨)
        self.settings = QSettings("MongPDFEditor", "MongPDFEditor")

        # 창/스플리터 크기 조절 중 매 순간 다시 그리면 버벅이므로, 조절이 멈춘 뒤 한 번만 렌더링
        self._resize_render_timer = QTimer(self)
        self._resize_render_timer.setSingleShot(True)
        self._resize_render_timer.timeout.connect(self._on_resize_settle)

        # 마지막으로 쓰던 모드도 함께 복원 (Wide는 모니터 상황에 따라 매번 다시 계산해야 하므로
        # 시작 모드로는 절대 쓰지 않고, single/two 둘 중 하나로만 복원한다)
        saved_mode = self.settings.value("view_mode", "single")
        self.view_mode = saved_mode if saved_mode in ("single", "two") else "single"

        # 모드별로 저장해둔 창 크기/위치가 있으면 함께 복원
        single_geom = self.settings.value("single_geometry", None, type=QRect)
        if single_geom is not None and not single_geom.isNull():
            self._mode_geometry["single"] = QRect(single_geom)
        two_geom = self.settings.value("two_geometry", None, type=QRect)
        if two_geom is not None and not two_geom.isNull():
            self._mode_geometry["two"] = QRect(two_geom)

        target_geom = self._mode_geometry.get(self.view_mode)
        if target_geom is not None:
            # 모니터 구성이 바뀌었을 수도 있으니(모니터를 뗐다 등) 지금 화면 안으로 맞춰서 복원
            self.setGeometry(self._fit_rect_to_screen(target_geom))
        else:
            # 모드별 기억값이 없으면(예전 버전에서 넘어온 경우 등) 예전 방식의 저장값으로 대체
            saved_geometry = self.settings.value("window_geometry")
            if saved_geometry is not None:
                self.restoreGeometry(saved_geometry)
            else:
                self.resize(self._default_single_width(), self._default_window_height())

        central = QWidget()
        main_layout = QVBoxLayout(central)
        main_layout.setContentsMargins(4, 4, 4, 4)
        main_layout.setSpacing(4)

        # 상단 바 (얇게: 여백/버튼 크기 축소)
        top_bar = QHBoxLayout()
        top_bar.setContentsMargins(0, 0, 0, 0)
        top_bar.setSpacing(6)

        compact_btn_style = qss_compact_btn()

        self.menu_btn = QPushButton("메뉴")       # ▾ 기호 대신 그린 삼각형 (글자 오른쪽)
        self.menu_btn.setLayoutDirection(Qt.RightToLeft)
        self.menu_btn.setIconSize(QSize(11, 5))
        self.menu_btn.setStyleSheet(compact_btn_style)
        self.menu_btn.clicked.connect(self._show_main_menu)
        top_bar.addWidget(self.menu_btn)

        self.main_menu = FadeMenu(self)
        install_menu_fade(self.main_menu)  # 나타날 때·사라질 때 부드럽게
        self.open_action = self.main_menu.addAction("PDF 열기\tCtrl+O", self.open_pdf)
        self.save_action = self.main_menu.addAction("저장하기\tCtrl+S", self.save_pdf)
        self.save_as_action = self.main_menu.addAction("다른 이름으로 저장하기\tAlt+V", self.save_pdf_as)
        self.main_menu.addSeparator()
        self.undo_action = self.main_menu.addAction("실행취소\tCtrl+Z", self.undo)
        self.redo_action = self.main_menu.addAction("재실행\tCtrl+Shift+Z", self.redo)
        self.main_menu.addSeparator()
        self.print_action = self.main_menu.addAction("인쇄\tCtrl+P", self.open_print_dialog)
        self.hwp_action = self.main_menu.addAction("HWP-PDF 변환...\tCtrl+H", self.open_hwp_converter_dialog)
        self.merge_action = self.main_menu.addAction("PDF 병합...\tCtrl+M", self.merge_multiple_pdfs)
        self.export_image_action = self.main_menu.addAction("이미지로 내보내기...\tCtrl+E", self.open_image_export_dialog)
        self.image_pdf_action = self.main_menu.addAction("이미지-PDF 변환...\tCtrl+I", self.open_image_to_pdf_dialog)
        self.page_number_action = self.main_menu.addAction("쪽 번호 넣기...", self.open_page_number_dialog)
        self.compress_action = self.main_menu.addAction("PDF 용량 줄이기...", self.open_compress_dialog)
        self.main_menu.addSeparator()
        self.theme_action = self.main_menu.addAction("테마...", self.open_theme_dialog)
        self.about_action = self.main_menu.addAction("프로그램 정보", self.show_about)
        self.main_menu.addSeparator()
        self.close_doc_action = self.main_menu.addAction("문서 닫기\tCtrl+F4", self.close_document)
        self.quit_action = self.main_menu.addAction("종료\tCtrl+Q", self.close)
        self.main_menu.set_paw(self.animal_key)   # 마우스를 올린 항목 앞에 발바닥
        # 실제 단축키 동작은 (메뉴가 열려있지 않아도 작동하도록) 아래쪽에 QShortcut으로 별도 등록됨
        # — 여기 텍스트의 '\t단축키'는 메뉴에 보여주기 위한 표시일 뿐, 실제 바인딩이 아니라서
        #   같은 키를 두 번 등록해 중복 실행되는 문제가 생기지 않는다.

        # Fusion 스타일은 비활성화된 메뉴 항목을 "살짝 어긋난 두 색을 겹쳐서" 도드라져
        # 보이게 그리는데(엠보싱 느낌), 이게 오히려 글자가 흐릿한 그림자만 남은 것처럼
        # 어색해 보일 수 있어서 — 그냥 평범한 회색 글씨로 보이도록 이 메뉴에만 스타일을
        # 따로 입힌다(스타일시트를 지정하면 Qt가 이 위젯에 한해 네이티브 스타일 대신
        # 이 규칙으로 그린다).
        # (메뉴 모양은 프로그램 전체 스타일 qss_app()에서 테마 색으로 그린다)

        self._sync_menu_actions_enabled()

        self.region_btn = QPushButton()
        self.region_btn.setCheckable(True)
        self.region_btn.setIcon(dashed_box_icon(THEME["text"]))
        self.region_btn.setIconSize(QSize(16, 16))
        self.region_btn.setFixedWidth(34)
        self.region_btn.setStyleSheet(compact_btn_style)
        self.region_btn.setToolTip("영역 가리기 — 끌어서 네모를 그리면 그 부분을 가립니다 (단일 보기)")
        self.region_btn.clicked.connect(lambda on: self.set_region_mode(on))
        top_bar.addWidget(self.region_btn)

        self.prev_btn = QPushButton("◀ 이전")
        self.prev_btn.setStyleSheet(compact_btn_style)
        self.prev_btn.clicked.connect(self.prev_page)
        top_bar.addWidget(self.prev_btn)

        self.next_btn = QPushButton("다음 ▶")
        self.next_btn.setStyleSheet(compact_btn_style)
        self.next_btn.clicked.connect(self.next_page)
        top_bar.addWidget(self.next_btn)

        top_bar.addWidget(QLabel("쪽 번호:"))
        self.page_input = EnterSafeLineEdit()
        self.page_input.setValidator(QIntValidator(1, 999999, self))
        self.page_input.setFixedWidth(60)
        self.page_input.setStyleSheet(qss_line_edit())
        # 이 칸에서 Enter를 누르면 이동만 하고, 인쇄로 이어지지 않도록 이 위젯이 이벤트를 직접 처리
        self.page_input.returnPressed.connect(self.go_to_page_from_input)
        top_bar.addWidget(self.page_input)

        self.status_label = QLabel("PDF를 열어주세요")
        top_bar.addWidget(self.status_label)
        top_bar.addStretch()

        # ---- 텍스트 검색 (Single/Two/Wide 버튼 바로 왼쪽) ----
        # 돋보기는 이모지(🔍) 대신 직접 그린 그림 — Windows에서 이모지 글꼴을 찾느라
        # 설치된 글꼴 전체를 훑으며 시작이 0.6초쯤 늦어지던 문제가 있었다.
        self.search_icon = QLabel()
        self.search_icon.setContentsMargins(0, 0, 3, 0)
        self._update_search_icon()
        top_bar.addWidget(self.search_icon)
        self.search_input = EnterSafeLineEdit()
        self.search_input.setPlaceholderText("검색")
        self.search_input.setFixedWidth(140)
        self.search_input.setStyleSheet(qss_line_edit())
        self.search_input.returnPressed.connect(self.find_next_match)
        top_bar.addWidget(self.search_input)
        top_bar.addSpacing(10)

        mode_btn_style = qss_choice_btn("3px 12px")

        self.single_mode_btn = QPushButton("Single")
        self.single_mode_btn.setCheckable(True)
        self.single_mode_btn.setChecked(self.view_mode == "single")
        self.single_mode_btn.setStyleSheet(mode_btn_style)
        self.single_mode_btn.setToolTip("Single 모드 (F1)")
        self.single_mode_btn.clicked.connect(lambda: self.set_view_mode("single"))
        top_bar.addWidget(self.single_mode_btn)

        self.two_mode_btn = QPushButton("Two")
        self.two_mode_btn.setCheckable(True)
        self.two_mode_btn.setChecked(self.view_mode == "two")
        self.two_mode_btn.setStyleSheet(mode_btn_style)
        self.two_mode_btn.setToolTip("Two 모드 (F2)")
        self.two_mode_btn.clicked.connect(lambda: self.set_view_mode("two"))
        top_bar.addWidget(self.two_mode_btn)

        self.wide_mode_btn = QPushButton("Wide")
        self.wide_mode_btn.setCheckable(True)
        self.wide_mode_btn.setStyleSheet(mode_btn_style)
        self.wide_mode_btn.setToolTip("Wide 모드 (F3)")
        self.wide_mode_btn.clicked.connect(lambda: self.set_view_mode("wide"))
        top_bar.addWidget(self.wide_mode_btn)

        self.mode_btn_group = QButtonGroup(self)
        self.mode_btn_group.setExclusive(True)
        self.mode_btn_group.addButton(self.single_mode_btn)
        self.mode_btn_group.addButton(self.two_mode_btn)
        self.mode_btn_group.addButton(self.wide_mode_btn)

        self.top_bar_widget = top_bar_widget = QWidget()
        top_bar_widget.setLayout(top_bar)
        top_bar_widget.setMaximumHeight(30)
        main_layout.addWidget(top_bar_widget)

        # 왼쪽: 북마크(목차) 목록 / 오른쪽: 페이지 뷰
        self.splitter = QSplitter(Qt.Horizontal)
        self.splitter.splitterMoved.connect(self.on_splitter_moved)
        self.splitter.setOpaqueResize(True)  # 드래그하는 동안에도 패널 폭이 실시간으로 바뀌도록 (썸네일 실시간 확대/축소)

        self.bookmark_tree = BookmarkTree()
        self.bookmark_tree.setHeaderHidden(True)
        self.bookmark_tree.itemClicked.connect(self.jump_to_bookmark)

        self.thumbnail_panel = ThumbnailPanel(self)

        # 왼쪽 패널: 상단 [북마크]/[페이지] 스위치 버튼 + 그 아래 스택(북마크 목록 또는 페이지 썸네일)
        self.side_panel = QWidget()
        side_layout = QVBoxLayout(self.side_panel)
        side_layout.setContentsMargins(0, 0, 0, 0)
        side_layout.setSpacing(0)

        switch_row = QHBoxLayout()
        switch_row.setContentsMargins(6, 6, 6, 4)
        switch_row.setSpacing(4)
        switch_btn_style = qss_choice_btn("4px 0px")
        self.bookmark_switch_btn = QPushButton("북마크")
        self.bookmark_switch_btn.setCheckable(True)
        self.bookmark_switch_btn.setChecked(True)
        self.bookmark_switch_btn.setStyleSheet(switch_btn_style)
        self.bookmark_switch_btn.clicked.connect(lambda: self.set_side_panel_view("bookmark"))
        switch_row.addWidget(self.bookmark_switch_btn)

        self.page_switch_btn = QPushButton("페이지")
        self.page_switch_btn.setCheckable(True)
        self.page_switch_btn.setStyleSheet(switch_btn_style)
        self.page_switch_btn.clicked.connect(lambda: self.set_side_panel_view("page"))
        switch_row.addWidget(self.page_switch_btn)

        self.side_switch_btn_group = QButtonGroup(self)
        self.side_switch_btn_group.setExclusive(True)
        self.side_switch_btn_group.addButton(self.bookmark_switch_btn)
        self.side_switch_btn_group.addButton(self.page_switch_btn)

        side_layout.addLayout(switch_row)

        self.side_stack = QStackedWidget()
        self.side_stack.addWidget(self.bookmark_tree)
        self.side_stack.addWidget(self.thumbnail_panel)
        side_layout.addWidget(self.side_stack, stretch=1)

        self.side_panel.hide()
        self.splitter.addWidget(self.side_panel)

        self.page_area = PageScrollArea(self.on_wheel_zoom, self.on_wheel_page, on_page_click=self.on_page_click)
        self.page_area.label.on_context_menu = self._show_page_context_menu
        self.page_area.label.on_region_done = self._on_region_drawn
        self.region_mode = False

        # 오른쪽: 페이지 뷰 + 문서 전체 진행 표시줄(항상 보임, 드래그하면 해당 쪽으로 이동)
        self.page_container = QWidget()
        page_container_layout = QHBoxLayout(self.page_container)
        page_container_layout.setContentsMargins(0, 0, 0, 0)
        page_container_layout.setSpacing(0)
        page_container_layout.addWidget(self.page_area, stretch=1)

        # 북마크 패널 on/off 화살표 — page_container 왼쪽 가장자리에 떠 있는 작은 버튼
        # (레이아웃에 넣지 않고 자유롭게 위치시켜서, 페이지 영역을 살짝 침범해도 무방하게 둔다)
        self.bookmark_toggle_btn = QPushButton("", self.page_container)
        self.bookmark_toggle_btn.setIconSize(QSize(6, 10))
        self._toggle_dir = "left"
        self.bookmark_toggle_btn.setFixedSize(14, 44)
        self.bookmark_toggle_btn.setCursor(Qt.PointingHandCursor)
        self.bookmark_toggle_btn.clicked.connect(self.toggle_bookmark_panel)
        self.bookmark_toggle_btn.setToolTip("사이드 바 펼치기/접기 (Tab)")
        self.bookmark_toggle_btn.setFocusPolicy(Qt.NoFocus)
        self.bookmark_toggle_btn.hide()  # 문서를 열기 전까지는 숨김

        # 문서를 열기 전 빈 화면 가운데에 보이는 동물 그림 + 안내 (클릭·드롭은 그대로 아래로 통과)
        self.empty_view = QWidget(self.page_container)
        self.empty_view.setStyleSheet("background: transparent;")
        ev_layout = QVBoxLayout(self.empty_view)
        ev_layout.setContentsMargins(0, 0, 0, 0)
        ev_layout.setSpacing(12)
        self.empty_pic = PetWidget(220, hop=True)
        self.empty_pic.clicked.connect(lambda: self._open_menu_from_friend(self.empty_pic, beside=True))
        ev_layout.addWidget(self.empty_pic, 0, Qt.AlignHCenter)

        # 위젯: 고른 친구가 창 오른쪽 아래에 늘 떠 있고, 누르면 메뉴가 열림 (메뉴 > 테마...에서 켜고 끔)
        self.friend_widget_on = self.settings.value("friend_widget", True, type=bool)
        # (문서가 없을 땐 빈 화면 가운데의 동물이 대신하므로, 문서를 열었을 때만 보임)
        self.friend_widget = PetWidget(76, hop=True, parent=self)
        self.friend_widget.set_animal(self.animal_key)
        self.friend_widget.clicked.connect(lambda: self._open_menu_from_friend(self.friend_widget))
        self.friend_widget.hide()
        self.done_stamp = DoneStamp(self)             # 작업 완료 도장 (오른쪽 아래 친구 옆)
        self.drop_hint = DropHint(self.page_container)  # 파일을 끌어올 때 표시

        # Wide 모드 진입 시 잠깐 떴다가 사라지는 안내(창 컨트롤이 없어져 당황할 수 있어서)
        # (QLabel + 스타일시트로 만들면 Windows에서 이 문구의 크기 계산 한 번에 1초 넘게 걸려
        #  시작이 느려졌다 — 직접 그리는 말풍선으로 바꿈)
        self.wide_hint_label = HintBubble("ESC 키를 누르면 이전 화면으로 돌아갑니다", self.page_container)
        self.wide_hint_label.hide()
        self._wide_hint_timer = QTimer(self)
        self._wide_hint_timer.setSingleShot(True)
        self._wide_hint_timer.timeout.connect(self.wide_hint_label.hide)

        self.page_progress_bar = QScrollBar(Qt.Vertical)
        self.page_progress_bar.setFixedWidth(10)
        self.apply_theme_styles()
        self.page_progress_bar.setRange(0, 0)
        self.page_progress_bar.setEnabled(False)
        self.page_progress_bar.valueChanged.connect(self.on_progress_bar_changed)
        page_container_layout.addWidget(self.page_progress_bar)

        self.splitter.addWidget(self.page_container)

        self.splitter.setStretchFactor(0, 0)
        self.splitter.setStretchFactor(1, 1)
        self.splitter.setSizes([0, 1000])
        main_layout.addWidget(self.splitter, stretch=1)

        # 북마크 패널을 드래그로 넓힐 때, PDF 뷰 폭은 고정하고 대신 창 전체를 넓히기 위한 상태값
        self._adjusting_splitter = False
        self._fixed_page_width = self.splitter.sizes()[1]

        self.setCentralWidget(central)
        # 이 레이아웃(툴바 버튼들, 렌더된 페이지 이미지 등)이 자기 내용물 크기를 근거로
        # 창의 '숨은 최소 크기'를 자동으로 강제하지 않도록 영구적으로 풀어둔다.
        # 창 크기는 항상 이 프로그램이 모드별 규칙(Single은 사용자가 정한 대로, Two는
        # Single의 2배 후 기억, Wide는 모니터 전체)으로 직접 관리하고, 문서 내용은 그
        # 크기 안에 맞춰 줄어들 뿐이어야 하는데 — Qt가 매 레이아웃 계산마다 툴바나 방금
        # 그려진 페이지 이미지의 자연스러운 크기를 창의 최소 크기로 재적용해버리면,
        # 우리가 의도적으로 창을 더 작게(또는 이전 크기로) 되돌리려는 요청이 조용히
        # 무시되는 문제가 있었다(Single↔Two 전환 시 폭이 예상대로 안 바뀌던 원인).
        main_layout.setSizeConstraint(QLayout.SetNoConstraint)
        # (0,0)을 주면 Qt가 "명시적 설정 없음 → 레이아웃 기준으로 자동 계산"으로 도로
        # 취급해버려서, 다음 레이아웃 계산(예: 페이지 다시 그리기) 때마다 툴바나 방금
        # 그려진 이미지 크기를 기준으로 창의 숨은 최소 크기가 되살아나는 문제가 있었다.
        # 사실상 0이나 다름없는 아주 작은 값(1,1)을 명시적으로 줘야 이 자동 재계산이
        # 다시는 안 일어나고, 창 크기는 항상 이 프로그램이 직접 관리하는 대로 유지된다.
        self.setMinimumSize(1, 1)
        self.set_nav_enabled(False)

        # Ctrl+O로도 파일을 열 수 있음
        QShortcut(QKeySequence("Ctrl+O"), self, activated=self.open_pdf)
        QShortcut(QKeySequence("Ctrl+P"), self, activated=self.open_print_dialog)
        QShortcut(QKeySequence("Ctrl+M"), self, activated=self.merge_multiple_pdfs)
        QShortcut(QKeySequence("Ctrl+H"), self, activated=self.open_hwp_converter_dialog)
        QShortcut(QKeySequence("Ctrl+E"), self, activated=self.open_image_export_dialog)
        QShortcut(QKeySequence("Ctrl+I"), self, activated=self.open_image_to_pdf_dialog)

        # 페이지 편집: 선택된 페이지 복사/잘라내기, 선택된 페이지 뒤에 붙여넣기
        QShortcut(QKeySequence("Ctrl+C"), self, activated=self.handle_ctrl_c)
        QShortcut(QKeySequence("Ctrl+X"), self, activated=self.cut_selected_pages)
        QShortcut(QKeySequence("Ctrl+V"), self, activated=self.paste_pages)
        QShortcut(QKeySequence("Ctrl+Z"), self, activated=self.undo)
        QShortcut(QKeySequence("Ctrl+Shift+Z"), self, activated=self.redo)
        QShortcut(QKeySequence("Ctrl+S"), self, activated=self.save_pdf)
        QShortcut(QKeySequence(Qt.Key_Delete), self, activated=self.delete_selected_pages)
        QShortcut(QKeySequence("Alt+V"), self, activated=self.save_pdf_as)
        QShortcut(QKeySequence("Ctrl+F4"), self, activated=self.close_document)
        QShortcut(QKeySequence("Ctrl+F"), self, activated=self.focus_search)
        QShortcut(QKeySequence("Ctrl+Q"), self, activated=self.close)
        # (Alt+F4도 Windows가 창 레벨에서 기본으로 처리해주는 표준 단축키라 여전히 동작함)

        QShortcut(QKeySequence("F1"), self, activated=lambda: self.set_view_mode("single"))
        QShortcut(QKeySequence("F2"), self, activated=lambda: self.set_view_mode("two"))
        QShortcut(QKeySequence("F3"), self, activated=lambda: self.set_view_mode("wide"))
        # 방향키 선택 이동: 문서 뷰/페이지뷰는 스크롤 영역(QScrollArea)이라, 클릭으로 포커스를 받으면
        # 방향키를 '자체 스크롤'로 먼저 소비해버려 메인 창 keyPressEvent까지 오지 않는다.
        # 그래서 앱 전체에서 키 입력을 먼저 살펴보고 선택 이동·쪽 넘기기로 가로챈다 (확대 중 스크롤 등은 그대로 둠).
        QApplication.instance().installEventFilter(self)

        # "연결 프로그램"으로 실행되어 PDF 경로가 인자로 넘어온 경우 자동으로 열기.
        # 창이 실제로 화면에 표시되어 레이아웃이 확정된 뒤에 로드해야
        # 뷰 영역 크기를 정확히 계산해서 처음부터 페이지 맞춤으로 표시된다.
        # 처음 실행하면 키보드 포커스는 문서 영역에 (방향키 = 쪽 넘기기, '문서 영역 중심')
        QTimer.singleShot(0, self.page_area.setFocus)
        # 바로 열지 않고 창이 실제로 화면에 나타난 뒤(showEvent)에 연다 — 암호 입력창이나
        # 오류 안내창이 '창도 없는 상태'에서 스플래시 뒤에 가려 뜨는 일을 막는다.
        self._pending_open_path = sys.argv[1] if len(sys.argv) > 1 else None

    def showEvent(self, event):
        super().showEvent(event)
        # "연결 프로그램"으로 받은 PDF는 창이 보이고 레이아웃이 확정된 뒤에 연다 (한 번만)
        if getattr(self, "_pending_open_path", None):
            path, self._pending_open_path = self._pending_open_path, None
            QTimer.singleShot(0, lambda: self.load_pdf(path))

    # ---------- 북마크 패널 폭 조절 시 창 전체 폭을 같이 조절 ----------
    def on_splitter_moved(self, pos, index):
        if self._adjusting_splitter:
            return
        sizes = self.splitter.sizes()
        bookmark_width, page_width = sizes[0], sizes[1]
        delta = page_width - self._fixed_page_width
        if delta == 0:
            return
        self._adjusting_splitter = True
        self.resize(self.width() - delta, self.height())
        self.splitter.setSizes([bookmark_width, self._fixed_page_width])
        self._adjusting_splitter = False

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if not self._adjusting_splitter and self.splitter.sizes()[1] > 0:
            # 사용자가 창 자체를 직접 리사이즈한 경우엔 PDF 뷰 폭 기준값을 갱신
            self._fixed_page_width = self.splitter.sizes()[1]
        self._position_bookmark_toggle()
        self._position_friend_widget()
        if not self.doc:
            QTimer.singleShot(0, self._update_empty_view)  # 레이아웃이 크기를 확정한 뒤 가운데로
        if self.doc:
            # 크기 조절이 계속되는 동안은 다시 그리지 않고, 120ms간 조용하면 그때 한 번만 그림
            self._resize_render_timer.start(120)

    def _on_resize_settle(self):
        # 사용자가 가장자리를 드래그해서 창 크기를 바꾼 뒤 멈췄을 때 호출됨.
        if not self._suppress_auto_switch:
            if self.view_mode == "single" and self._maybe_auto_switch_to_two():
                return  # 모드 전환 시 자체적으로 렌더링을 예약하므로 중복 렌더링 방지
            if self.view_mode == "two" and self._maybe_auto_switch_to_single():
                return
        self.render_current_page()

    def _two_mode_width_threshold(self):
        """Two 모드가 페이지를 그릴 때와 같은 기준(세로 맞춤 배율)으로,
        페이지 2장 + 간격이 필요로 하는 폭과 현재 쓸 수 있는 폭을 계산해 반환.
        문서가 없거나 페이지 크기가 이상하면 None."""
        if not self.doc:
            return None
        page = self.doc[self.current_page]
        pw_pt, ph_pt = page.rect.width, page.rect.height
        if pw_pt <= 0 or ph_pt <= 0:
            return None

        vw = self.page_area.viewport().width()
        vh = self.page_area.viewport().height()
        margin, gap = 9, 10
        avail_h = max(vh - margin * 2, 10)
        avail_w = max(vw - margin * 2, 10)

        scale = avail_h / ph_pt
        needed_width_for_two = 2 * pw_pt * scale + gap
        return needed_width_for_two, avail_w

    def _maybe_auto_switch_to_two(self) -> bool:
        result = self._two_mode_width_threshold()
        if result is None:
            return False
        needed_width_for_two, avail_w = result
        if needed_width_for_two <= avail_w:
            # 자동전환이므로 창 크기는 사용자가 이미 늘려놓은 그대로 두고 모드만 바꾼다.
            # 이 순간의 창 크기를 Single의 기억값으로 남기지도 않는다 — 안 그러면 나중에
            # Single로 돌아갔을 때 그 값이 복원되면서 다시 곧바로 Two로 재전환되는
            # 악순환이 생긴다.
            self.set_view_mode("two", save_old_geometry=False, adjust_geometry=False)
            return True
        return False

    def _maybe_auto_switch_to_single(self) -> bool:
        result = self._two_mode_width_threshold()
        if result is None:
            return False
        needed_width_for_two, avail_w = result
        # 히스테리시스: 넓힐 때 기준의 85% 밑으로 확실히 좁아져야 되돌아간다.
        # 그래야 경계 부근에서 창을 미세 조정할 때 Single↔Two가 반복 전환(깜빡임)되지 않는다.
        if avail_w < needed_width_for_two * 0.85:
            self.set_view_mode("single", save_old_geometry=False, adjust_geometry=False)
            return True
        return False

    def _position_bookmark_toggle(self):
        btn = self.bookmark_toggle_btn
        y = max(0, (self.page_container.height() - btn.height()) // 2)
        btn.move(0, y)
        btn.raise_()
        self._position_wide_hint()
        self._update_empty_view()

    def _position_wide_hint(self):
        label = self.wide_hint_label
        seams = self._get_monitor_seams_in_viewport() if self.view_mode == "wide" else []
        if seams:
            # 실제 모니터 경계를 알 수 있으면, 1번 모니터의 정중앙에 배치
            x = max(0, seams[0] // 2 - label.width() // 2)
        else:
            # 모니터 정보를 못 구하면 전체 폭의 1/4 지점(모니터 2대가 같은 폭이라는 가정)
            x = max(0, self.page_container.width() // 4 - label.width() // 2)
        label.move(x, 16)
        label.raise_()

    def _show_wide_hint(self):
        self._position_wide_hint()
        self.wide_hint_label.show()
        self.wide_hint_label.raise_()
        self._wide_hint_timer.start(4000)  # 4초 뒤 자동으로 사라짐

    # ---------- 줌 ----------
    def on_wheel_zoom(self, direction: int):
        if not self.doc:
            return
        if direction > 0:
            self.zoom = min(MAX_ZOOM, self.zoom * ZOOM_STEP)
        else:
            self.zoom = max(MIN_ZOOM, self.zoom / ZOOM_STEP)
        self.render_current_page()

    def on_wheel_page(self, direction: int):
        # 페이지 맞춤 상태에서 휠을 굴렸을 때: 위로 굴리면 이전, 아래로 굴리면 다음.
        step = self._page_step()
        if direction > 0:
            self.jump_by(-step)
        else:
            self.jump_by(step)

    def jump_by(self, delta: int):
        if not self.doc:
            return
        self._navigate_to(self.current_page + delta)

    # ---------- 모드별 기본(최초) 창 크기 계산 ----------
    # 예전엔 Two 모드의 기본 폭을 "Single 모드 지금 폭의 2배"처럼 상대적으로 계산했는데,
    # 이러면 Single 자체가 (툴바 등 레이아웃 사정으로) 원하는 크기로 못 줄어드는 문제가
    # 생겼을 때 그 오차가 Two에도 그대로 곱절로 번지는 등 불안정했다. 대신 "A4(또는 지금
    # 열려있는 문서) 1쪽/2쪽이 실제 크기(1pt=1px) 그대로 다 보이는 폭"이라는, 문서 자체의
    # 물리적 크기에서 직접 계산되는 절대적인 기준으로 바꿔서 안정성을 높인다.
    DEFAULT_SIZE_SAFETY_MARGIN = 40  # 스크롤바/창 테두리 등을 감안한 아주 약간의 여백
    DEFAULT_SIZE_CHROME_HEIGHT = 160  # 상단 툴바 + 하단 상태바 등이 차지하는 세로 여유분 추정치

    def _reference_page_size_pt(self):
        """기본 창 크기 계산의 기준이 되는 '표준 문서 1쪽' 크기(pt) — 항상 A4로 고정한다.
        지금 열려 있는 문서의 실제 크기를 쓰지 않는 이유: 그러면 A4보다 훨씬 큰 문서를
        열었을 때 기본 창 크기 자체가 화면 밖으로 튀어나갈 정도로 커져버린다. 큰 문서는
        (이 고정된) 기본 창 크기 안에 맞춰 페이지 쪽을 줄여서 보여주면 된다 — 렌더링
        단계의 기존 축소 로직이 이미 그 역할을 담당하고 있다."""
        return 595.0, 842.0  # A4 (pt)

    def _default_single_width(self) -> int:
        """Single 모드 기본 폭 = 페이지뷰 폭(지금 접혀 있어도, 나중에 펼칠 걸 감안해서 미리
        반영) + 문서 1쪽이 실제 크기 그대로 다 보이는 폭 + 아주 약간의 여백."""
        pw_pt, _ = self._reference_page_size_pt()
        return int(ThumbnailPanel.preferred_width(2) + pw_pt + self.DEFAULT_SIZE_SAFETY_MARGIN)

    def _default_two_width(self) -> int:
        """Two 모드 기본 폭 = 페이지뷰 폭 + 문서 2쪽이 실제 크기 그대로 다 보이는 폭
        (두 쪽 사이 간격 포함) + 아주 약간의 여백."""
        pw_pt, _ = self._reference_page_size_pt()
        return int(ThumbnailPanel.preferred_width(2) + pw_pt * 2 + 10 + self.DEFAULT_SIZE_SAFETY_MARGIN)

    def _default_window_height(self) -> int:
        """기본 창 높이 = 문서 1쪽이 실제 크기 그대로 다 보이는 높이 + 툴바/상태바 등 여유."""
        _, ph_pt = self._reference_page_size_pt()
        return int(ph_pt + self.DEFAULT_SIZE_CHROME_HEIGHT)

    def _two_mode_spread_start(self, idx: int) -> int:
        """Two 모드에서 idx가 속한 스프레드의 시작 페이지(0-index)를 계산.
        1쪽(idx=0)은 혼자 오른쪽에, 이후 (2,3),(4,5)... 짝수-홀수 순으로 묶여
        홀수 쪽(1-index)이 항상 오른쪽에 오도록 한다."""
        if idx <= 0:
            return 0
        return 1 + ((idx - 1) // 2) * 2

    def _wide_segments(self):
        """Wide 모드 뷰포트를 모니터 경계 기준으로 나눈 (시작x, 폭) 목록.
        모니터가 하나뿐이거나 경계 정보가 없으면 뷰포트 전체가 구간 하나가 된다.
        사이드 패널(북마크/페이지뷰)이 펼쳐져 있으면 그만큼 첫 구간의 폭만 줄어들고,
        나머지 구간(다른 모니터들)은 영향을 받지 않는다 — 실제 뷰포트 자체가 이미
        사이드 패널만큼 줄어든 상태에서 시작하기 때문."""
        viewport_size = self.page_area.viewport().size()
        vw = viewport_size.width()
        margin = 9
        if vw <= 0:
            return [(margin, 10)]
        seams = sorted(s for s in self._get_monitor_seams_in_viewport() if margin < s < vw - margin)
        starts = [margin] + seams
        ends = seams + [vw - margin]
        return [(s, max(e - s, 1)) for s, e in zip(starts, ends)]

    def _wide_page_scale(self) -> float:
        """Wide 모드에서 쓸 '고정' 페이지 배율.
        여러 모니터에 걸쳐 있을 때, 사이드 패널이 펼쳐져 있으면 그 모니터(첫 구간)만
        폭이 줄어들고 나머지 모니터는 온전한 폭 그대로다. 그래서 '가장 넓은 구간'을
        사이드바에 안 잘린 진짜 모니터 폭으로 보고, 그 폭에 정확히 3장이 들어가도록
        배율을 고정한다 — 이래야 사이드 패널을 펼쳐도 다른 모니터들은 계속 3장 그대로
        유지되고, 사이드바가 파고든 모니터만 자연스럽게 장수가 줄어든다.
        (3장이 세로 공간을 넘칠 정도로 큰 페이지라면, 세로에 맞춰 한 번 더 줄어든다.)"""
        if not self.doc or len(self.doc) == 0:
            return 1.0
        ref = self.doc[0]  # 대부분 문서는 페이지 크기가 균일하므로 1쪽을 기준으로 삼는다
        pw_pt, ph_pt = ref.rect.width, ref.rect.height
        if pw_pt <= 0 or ph_pt <= 0:
            return 1.0

        viewport_size = self.page_area.viewport().size()
        vh = viewport_size.height()
        if vh <= 0:
            return 1.0

        margin, gap = 9, 10
        avail_h = max(vh - margin * 2, 10)
        max_scale_by_height = avail_h / ph_pt

        segments = self._wide_segments()
        reference_w = max(width for _, width in segments)

        TARGET_PAGES_PER_MONITOR = 3
        total_gap = gap * (TARGET_PAGES_PER_MONITOR - 1)
        rounding_slack = TARGET_PAGES_PER_MONITOR * 2
        scale_for_target = (
            (reference_w - total_gap - rounding_slack) / (TARGET_PAGES_PER_MONITOR * pw_pt)
        )
        return max(min(scale_for_target, max_scale_by_height), 0.01)

    def _wide_seg_page_count(self, width: float, page_disp_w: float, gap: int) -> int:
        """구간 폭 안에 고정 크기 페이지가 몇 장 들어가는지 계산.
        이름만 다를 뿐 물리적으로 같은 크기인 모니터들도, 창 테두리·사이드바 여백이
        경계(seam)를 기준으로 정확히 대칭 배분되지 않아 실제로는 몇 픽셀(보통 10~20px
        이내) 차이가 나곤 한다. 이 정도 오차로 페이지가 한 장씩 덜 들어간 것처럼 계산되는
        걸 막기 위해, 아주 약간의 반올림 여유(tolerance)를 두고 나눗셈한다."""
        rounding_tolerance = 20
        return max(0, int((width + gap + rounding_tolerance) // (page_disp_w + gap)))

    def _wide_pages_per_row(self) -> int:
        """Wide 모드에서 한 줄에 보여줄 '고정' 총 장수. 창 크기가 같은 한 항상 같은 값을
        내놓아서, 문서 끝까지 갔다가 되돌아와도 묶음 경계가 절대 흔들리지 않게 한다.

        _wide_page_scale()으로 정한 고정 배율을 그대로 쓰고, 모니터 구간마다 독립적으로
        몇 장이 들어가는지 센 뒤 합산한다(한 구간에 남는 공간이 있어도 다른 구간으로
        넘기지 않음 — 모니터마다 자기 몫만큼만 채워지게 하기 위함)."""
        if not self.doc or len(self.doc) == 0:
            return 1
        ref = self.doc[0]
        pw_pt = ref.rect.width
        if pw_pt <= 0:
            return 1
        gap = 10
        scale = self._wide_page_scale()
        page_disp_w = pw_pt * scale
        total = sum(self._wide_seg_page_count(width, page_disp_w, gap) for _, width in self._wide_segments())
        return max(1, min(total, len(self.doc)))

    def _wide_group_start(self, idx: int) -> int:
        """Wide 모드에서 idx가 속한 '고정 묶음'의 시작 페이지(0-index).
        1쪽부터 _wide_pages_per_row()장씩(예: 1~6, 7~12, 13~18 ...) 항상 같은 경계로 묶여서,
        뒤로 갔다가 다시 돌아와도(또는 아무 페이지로 바로 점프해도) 매번 똑같은 묶음이 나온다."""
        n = self._wide_pages_per_row()
        return (max(0, idx) // n) * n

    def _sync_document_view_to(self, target: int):
        """문서 뷰가 target 페이지를 보여주도록 스프레드/묶음 시작 위치(_row_anchor)만 맞춘다.
        _navigate_to와 달리 selected_pages는 그대로 둔다 — 페이지 썸네일에서 선택해둔 페이지들은
        (복사/잘라내기/삭제 대상이므로) 문서 뷰를 이동한다고 해서 사라지면 안 되기 때문."""
        if not self.doc:
            return
        target = max(0, min(target, len(self.doc) - 1))
        if self.view_mode == "two":
            self._row_anchor = self._two_mode_spread_start(target)
        elif self.view_mode == "wide":
            self._row_anchor = self._wide_group_start(target)
        else:
            self._row_anchor = target
        self.current_page = target
        self.zoom = MIN_ZOOM
        self.render_current_page()

    def _navigate_to(self, target: int):
        if not self.doc:
            return
        target = max(0, min(target, len(self.doc) - 1))
        if self.view_mode == "two":
            self._row_anchor = self._two_mode_spread_start(target)
            self.current_page = target  # 스프레드는 시작 기준으로, 선택은 실제 요청한 페이지로
        elif self.view_mode == "wide":
            self._row_anchor = self._wide_group_start(target)
            self.current_page = target  # 묶음은 고정 경계 기준으로, 선택은 실제 요청한 페이지로
        else:
            self.current_page = target
            self._row_anchor = target
        # Two/Wide에서는 페이지 이동(넘기기/북마크/쪽번호 등) 때마다 선택 상태를 다시 비운다 —
        # 클릭으로 다시 선택하기 전까지는 테두리도 없고 Enter도 반응하지 않는다.
        if self.view_mode in ("two", "wide"):
            self.selected_pages = set()
        else:
            # Single은 '지금 보는 쪽 = 선택된 쪽'으로 취급한다 — 페이지뷰에서도 그 쪽이 선택 표시되고,
            # 예전에 페이지뷰에서 골라둔 다른 쪽이 남아 Enter/복사/삭제 대상이 엇갈리는 일이 없게 한다.
            self.selected_pages = {target}
        self.zoom = MIN_ZOOM
        self.render_current_page()
        # 페이지뷰도 지금 쪽을 따라 가운데로 이동 (모든 모드 공통)
        self._center_thumb(target)

    def set_view_mode(self, mode: str, save_old_geometry: bool = True, adjust_geometry: bool = True):
        if mode == self.view_mode:
            return
        old_mode = self.view_mode

        if mode == "wide" and self.splitter.sizes()[0] > 0:
            # Wide 모드는 화면을 최대한 넓게 쓰는 게 목적이라, 사이드 패널(북마크/페이지뷰)을
            # 접은 상태로 시작하는 걸 기본값으로 한다. (한 번 들어간 뒤에 사용자가 직접
            # 펼치는 것까지 막지는 않음 — 여기서는 '진입 시점'의 기본값만 정한다.)
            self.toggle_bookmark_panel()

        if adjust_geometry:
            # 모드 전환으로 인한 창 크기 변경(예: Single로 복원된 폭이 공교롭게 Two 자동전환
            # 기준을 넘는 경우) 자체가 또 다른 자동전환을 유발하지 않도록 잠깐 억제해둔다.
            self._suppress_auto_switch = True
            QTimer.singleShot(250, lambda: setattr(self, "_suppress_auto_switch", False))

        # Single/Two를 떠날 때는 그 시점의 창 크기/위치를 그 모드의 '기억값'으로 저장해둔다
        # (사용자가 그 모드에서 직접 리사이즈했다면, 그 마지막 값이 저장됨).
        # geometry() 대신 normalGeometry()를 써서, 창이 최대화된 상태였더라도
        # '최대화 이전의 정상 크기'가 저장되도록 한다 (안 그러면 최대화 크기가 오염되어 저장됨).
        if save_old_geometry and old_mode in ("single", "two"):
            self._mode_geometry[old_mode] = QRect(self.normalGeometry())

        if mode == "wide":
            # Wide로 전환하기 직전 모드/창 크기를 기억해뒀다가, 나중에 돌아올 때 복원 (ESC 포함)
            self._pre_wide_mode = old_mode
            self._pre_wide_geometry = self.saveGeometry()
            self.view_mode = mode
            self._resize_to_span_monitors()
        elif not adjust_geometry:
            # 자동전환(사용자가 가장자리를 드래그해서 이미 원하는 크기로 만든 상태) —
            # 창 크기는 전혀 건드리지 않고 모드만 바꾼다. 대신 이 크기를 그 모드의
            # 새 기억값으로 남겨서, 다음에 그 모드로 다시 올 때 이 크기가 재사용되게 한다.
            self.view_mode = mode
            self._mode_geometry[mode] = QRect(self.normalGeometry())
        else:
            self.view_mode = mode
            if old_mode == "wide" and mode == self._pre_wide_mode and self._pre_wide_geometry is not None:
                # Wide 진입 직전과 '같은' 모드로 돌아가는 경우에만 그 상태를 그대로 복원
                self.restoreGeometry(self._pre_wide_geometry)
                self._pre_wide_geometry = None
                self._mode_geometry[mode] = QRect(self.normalGeometry())
            else:
                if old_mode == "wide":
                    # Wide에서 왔지만 진입 직전과 다른 모드로 바로 전환한 경우:
                    # 저장해둔 pre-wide 상태는 이제 의미가 없으니 정리
                    self._pre_wide_geometry = None
                if mode == "two":
                    # Two 모드는 위치(x,y)와 높이는 항상 Single 모드의 최신 값을 그대로
                    # 따라가지만, 폭만큼은 Two 고유의 값을 따로 기억해서 쓴다.
                    # 이번 실행에서 Two를 한 번도 안 썼으면(=기억값이 없으면), A4 문서
                    # 2쪽이 실제 크기로 다 보이는 폭으로 넓히는 게 이 프로그램의 기본
                    # 동작이고, 그 값을 이후 계속 재사용하도록 기억해둔다. (한 번 정해지면
                    # 창 크기는 그대로 두고, 문서가 그보다 크면 창을 더 키우는 대신 페이지
                    # 쪽을 줄여서 맞춘다 — 표준(A4)보다 큰 문서에 대한 예외 규정.)
                    #
                    # 기억된 Two 폭이 이 기본 폭(A4 2쪽 기준 최소치)보다도 좁다면 낡은
                    # 값으로 보고 버리고 다시 계산한다 — 예전에 더 작은 화면에서 억지로
                    # 좁게 맞춰졌던 값이 계속 남아있는 것을 방지.
                    single_ref = self._mode_geometry.get("single") or QRect(self.normalGeometry())
                    remembered_two = self._mode_geometry.get("two")
                    if remembered_two is not None and remembered_two.width() >= self._default_two_width():
                        # 기억한 Two 폭 그대로, Single 창을 가운데 두고 좌우로 똑같이 넓힌다
                        # (모니터를 벗어나면 _restore_mode_geometry가 위치만 옮겨 경계에 맞춤)
                        rect = QRect(0, single_ref.y(), remembered_two.width(), single_ref.height())
                        rect.moveLeft(single_ref.center().x() - remembered_two.width() // 2)
                        self._restore_mode_geometry(rect)
                    else:
                        self._apply_default_two_geometry()
                elif self._mode_geometry.get(mode) is not None:
                    self._restore_mode_geometry(self._mode_geometry[mode])

        # 버튼 체크 상태를 실제 모드와 맞춤 (ESC 등 버튼 클릭이 아닌 경로로 전환된 경우 대비)
        {"single": self.single_mode_btn, "two": self.two_mode_btn, "wide": self.wide_mode_btn}[mode].setChecked(True)

        # 모드가 바뀌면 이전 선택은 의미가 없어지므로 초기화 (Two/Wide는 다시 클릭해야 선택됨)
        self.selected_pages = {self.current_page} if (mode == "single" and self.doc) else set()

        self._row_anchor = self.current_page
        self.zoom = MIN_ZOOM
        if self.doc:
            # 특히 Wide 전환 시 창을 두 모니터에 걸치도록 리사이즈하는데, 그 처리가 완전히
            # 끝나기 전에 바로 그리면 아직 옛 크기 기준이라 모니터2쪽이 비어 보일 수 있다.
            # 다음 이벤트 루프로 미뤄서 리사이즈가 확정된 뒤에 그리도록 하고,
            # Wide는 창 관리자 협상이 더 걸릴 수 있어 안전하게 한 번 더 재확인한다.
            QTimer.singleShot(0, self.render_current_page)
            if mode == "wide":
                QTimer.singleShot(120, self.render_current_page)
            self._center_thumb(self.current_page)

        if mode == "wide":
            # 창 컨트롤(타이틀바)이 사라져 당황할 수 있으므로, 돌아가는 방법을 잠깐 안내
            QTimer.singleShot(150, self._show_wide_hint)

    def _restore_mode_geometry(self, rect: QRect):
        """모드별로 기억해둔 크기/위치를 적용한다. 창이 최대화된 상태면 먼저 그 상태를
        해제하고 나서 적용해야 창 관리자가 요청을 무시하거나 어정쩡하게 처리하지 않는다.

        그리고 Qt가 레이아웃을 기준으로 자동 계산해두는 '창의 최소 크기'도 명시적으로
        풀어준다 — 방금 전 모드에서 넓은 페이지 이미지를 그려뒀다면(예: Two 모드에서
        2쪽을 나란히 그린 경우), 그 이미지 크기가 창의 숨은 최소 폭으로 남아서, 그보다
        작은 크기로 줄이려는 setGeometry() 요청이 소리 없이 무시되는 문제가 있었다
        (Single↔Two를 오갈 때 폭이 안 줄어들거나 안 넓어지는 것처럼 보이던 원인)."""
        if self.windowState() & Qt.WindowMaximized:
            self.setWindowState(self.windowState() & ~Qt.WindowMaximized)
        self.setMinimumSize(1, 1)
        self.setGeometry(self._fit_rect_to_screen(rect))

    def _fit_rect_to_screen(self, rect: QRect) -> QRect:
        """창 크기는 그대로 두고 '위치만' 옮겨서 모니터 작업 영역(작업 표시줄 제외) 안에 들어오게 한다.
        오른쪽(아래)으로 넘치면 그쪽 끝을 모니터 경계에 맞추고, 왼쪽(위)으로 넘치면 그쪽 끝을 맞춘다.
        창이 모니터보다 크면 왼쪽·위(제목 표시줄과 창 컨트롤 쪽)를 우선해서 맞춘다."""
        rect = QRect(rect)
        screen = (QApplication.screenAt(rect.center()) or QApplication.screenAt(rect.topLeft())
                  or self.screen() or QApplication.primaryScreen())
        if screen is None:
            return rect
        avail = screen.availableGeometry()
        fg, g = self.frameGeometry(), self.geometry()
        title = g.top() - fg.top() if self.isVisible() and g.top() > fg.top() else 31   # 제목 표시줄 높이
        top_min = avail.top() + title
        if rect.right() > avail.right():
            rect.moveRight(avail.right())
        if rect.left() < avail.left():
            rect.moveLeft(avail.left())
        if rect.bottom() > avail.bottom():
            rect.moveBottom(avail.bottom())
        if rect.top() < top_min:
            rect.moveTop(top_min)
        return rect

    def _apply_default_two_geometry(self):
        """Two 모드를 이번 실행에서 처음 쓸 때: A4 문서 2쪽이 실제 크기(1pt=1px) 그대로
        다 보이는 폭으로 창을 넓힌다(페이지뷰 폭 + 여백 포함, _default_two_width() 참고).

        Single 모드의 '지금 폭'에 비례해서 계산하지 않는 이유: Single 자체가 툴바 등
        레이아웃 사정으로 원하는 크기로 못 줄어드는 경우가 있었는데, 그럴 때 Single을
        기준으로 곱절로 계산하면 그 오차까지 같이 커져서 두 모드 다 불안정해지는
        문제가 있었다. 대신 문서 자체의 물리적 크기(A4)에서 곧장 계산하는 절대적인
        기준을 쓰면 Single의 현재 상태와 완전히 무관해져서 항상 안정적이다.
        A4보다 큰 문서는 이 고정된 창 크기 안에서 페이지 쪽을 줄여서 보여주면 된다
        (렌더링 단계의 기존 축소 로직이 담당) — 표준(A4)보다 큰 문서에 대한 예외 규정.
        한 번 정해진 폭은 _mode_geometry['two']에 저장되어 이후 계속 재사용된다."""
        base = self._mode_geometry.get("single") or QRect(self.normalGeometry())
        new_width = self._default_two_width()

        # 어느 모니터를 기준으로 확장할지는 "지금 위젯이 붙어있다고 스스로 아는 화면"
        # (self.screen())이 아니라, 방금 저장해둔 Single 모드의 실제 좌표(base)가 물리적으로
        # 어느 모니터 위에 있는지를 직접 물어봐서 정한다. self.screen()은 그 시점의 내부
        # 캐시된 연결 상태에 의존하는데, 이게 갱신되기 전이면 엉뚱하게 주 모니터로
        # 떨어지면서 "모니터2에 있던 창이 Two로 바꾸는 순간 모니터1로 튀는" 문제가 생긴다.
        screen = QApplication.screenAt(base.center())
        if screen is None:
            screen = QApplication.screenAt(base.topLeft())
        screen = screen or self.screen() or QApplication.primaryScreen()
        if screen is not None:
            new_width = min(new_width, screen.availableGeometry().width())  # 초기값이 모니터 폭보다 크면 상한
        # Single 창을 가운데 두고 좌우로 똑같이 넓힌다 (넘치면 위치만 옮겨 경계에 맞춤)
        new_rect = QRect(base.center().x() - new_width // 2, base.y(), new_width, base.height())
        self._restore_mode_geometry(new_rect)
        # 폭은 화면 맞춤으로 바뀌지 않으므로(위치만 옮김) 방금 정한 값을 그대로 기억한다.
        # normalGeometry()는 창 관리자가 아직 반영하기 전일 수 있어 믿지 않는다.
        self._mode_geometry["two"] = QRect(new_rect)

    def _resize_to_span_monitors(self):
        screens = QApplication.screens()
        if len(screens) >= 2:
            combined = QRect()
            for s in screens:
                combined = combined.united(s.geometry())
        else:
            # 모니터가 하나뿐이면(가장 흔한 경우) "여러 모니터를 다 채운다"는 의도를
            # 그대로 옮겨서, 지금 창이 있는 모니터 전체를 채운다. 예전엔 여기서 아무 것도
            # 안 하고 그냥 반환했는데, 그러면 창이 화면 가운데 있다가 Wide로 전환할 때
            # (다른 폭 계산 로직 때문에) 오른쪽으로만 넓어지고 왼쪽은 그대로인 것처럼
            # 보이는 문제가 있었다.
            screen = QApplication.screenAt(self.normalGeometry().center()) or QApplication.primaryScreen()
            if screen is None:
                return
            combined = QRect(screen.availableGeometry())

        # 창이 최대화된 상태로 있으면 setGeometry() 요청을 창 관리자가 무시하거나
        # 일부만 반영해서, 모니터2 쪽이 비어 보이는 문제가 생긴다 — 먼저 최대화를 해제한다.
        if self.windowState() & Qt.WindowMaximized:
            self.setWindowState(self.windowState() & ~Qt.WindowMaximized)
        # 직전 모드에서 그려둔 콘텐츠가 남긴 숨은 최소 크기도 풀어준다(아래 참고).
        self.setMinimumSize(1, 1)

        # 창 크기가 모니터 경계와 정확히 딱 맞아떨어지면, 일부 창 관리자(KWin 포함)가
        # 이를 '사실상 전체화면'으로 판단해 타이틀바/테두리를 자동으로 숨겨버리는 경우가 있다.
        # 한쪽 변을 1px씩 안쪽으로 줄여서 이 감지를 피한다 (시각적으로는 거의 티가 안 남).
        combined = combined.adjusted(0, 0, -1, -1)
        self._wide_target_geometry = QRect(combined)  # 아래 seam 계산에서 창 관리자 확정을 기다리지 않고 씀
        self.setGeometry(combined)

    def _get_monitor_seams_in_viewport(self):
        """페이지 뷰 영역(page_area 뷰포트) 좌표계 기준으로, 모니터와 모니터 사이 경계가 되는
        x좌표 목록을 반환한다. Wide 모드에서 페이지가 이 경계에 걸쳐 잘려 보이는 걸 막기 위함.

        뷰포트의 실제 화면상 절대 위치는 mapToGlobal()로 구하는 게 정석이지만, Wide 모드
        진입 직후에는 방금 요청한 창 이동/리사이즈를 창 관리자(특히 X11 계열)가 아직
        비동기로 확정하기 전이라 mapToGlobal()이 옛 위치를 돌려주는 경우가 있었다(그러면
        모니터 경계 위치가 잘못 계산돼 한쪽 모니터가 실제보다 좁게 보이는 문제로 이어짐).
        그래서 창의 절대 위치는 우리가 _resize_to_span_monitors()에서 직접 지정해둔 목표
        좌표(_wide_target_geometry)를 신뢰하고, 거기에 "뷰포트가 창 안에서 상대적으로 어디
        있는지"(사이드바 폭 등, 위젯 트리 내부 배치라 창 관리자 확정을 기다릴 필요 없이
        항상 즉시 정확한 값)만 더해서 절대 위치를 스스로 계산한다."""
        screens = QApplication.screens()
        if len(screens) < 2:
            return []
        local_offset_x = self.page_area.viewport().mapTo(self, QPoint(0, 0)).x()
        if self.view_mode == "wide" and self._wide_target_geometry is not None:
            origin_x = self._wide_target_geometry.x() + local_offset_x
        else:
            origin_x = self.page_area.viewport().mapToGlobal(QPoint(0, 0)).x()
        sorted_screens = sorted(screens, key=lambda s: s.geometry().x())
        seams = []
        for s in sorted_screens[1:]:
            seam_x = s.geometry().x() - origin_x
            if seam_x > 0:
                seams.append(seam_x)
        return seams

    def toggle_bookmark_panel(self):
        if self.splitter.sizes()[0] > 0:
            current_width = self.splitter.sizes()[0]
            self._bookmark_saved_width = current_width
            total = sum(self.splitter.sizes())
            self.splitter.setSizes([0, total])
            self._fixed_page_width = total
            self._set_toggle_arrow("right")
            self._kb_target = "doc"  # 사이드 바를 접으면 방향키는 다시 문서 영역 중심으로
        else:
            total = sum(self.splitter.sizes())
            bw = min(self._bookmark_saved_width, max(total - 100, 0))
            self.splitter.setSizes([bw, total - bw])
            self._fixed_page_width = total - bw
            self._set_toggle_arrow("left")
            self._maybe_build_thumbnails()  # 접혀 있다가 방금 펼쳐졌고, 페이지 탭이 보이는 상태라면 이제야 처음 그림
        self._position_bookmark_toggle()
        if self.doc:
            QTimer.singleShot(0, self.render_current_page)

    def set_side_panel_view(self, which: str):
        """왼쪽 패널 상단 [북마크]/[페이지] 스위치 — which는 'bookmark' 또는 'page'.
        여기서는 어떤 탭을 보여줄지만 정하고, 실제 썸네일 렌더링 여부는 패널이
        화면에 실제로 펼쳐져 있는지에 따라 _maybe_build_thumbnails가 따로 판단한다
        (접힌 채로는 안 쓸 수도 있는 썸네일을 미리 만들 필요가 없기 때문)."""
        if which == "bookmark":
            self.side_stack.setCurrentWidget(self.bookmark_tree)
            self.bookmark_switch_btn.setChecked(True)
            self._kb_target = "doc"  # 북마크 탭으로 바꾸면 방향키는 문서 영역 중심으로
        else:
            self.side_stack.setCurrentWidget(self.thumbnail_panel)
            self.page_switch_btn.setChecked(True)
            self._maybe_build_thumbnails()

    def _maybe_build_thumbnails(self):
        """사이드 패널이 실제로 펼쳐져 있고(=splitter 폭이 0보다 크고) 지금 보이는 탭이
        [페이지]이며, 아직 한 번도 썸네일을 안 만들었다면 그때 처음 만든다.
        패널이 접혀 있는 동안은(기본적으로 잘 안 쓰는 경우) 아무 것도 그리지 않아서,
        큰 문서를 열 때 안 보이는 썸네일까지 미리 그리느라 버벅이는 일이 없다."""
        if not self.doc or self.splitter.sizes()[0] <= 0:
            return
        if self.side_stack.currentWidget() is not self.thumbnail_panel:
            return
        if self.thumbnail_panel._thumb_widgets:
            return
        self.thumbnail_panel.rebuild()

    # ---------- 파일 열기 / 북마크 ----------
    def set_nav_enabled(self, enabled: bool):
        self.prev_btn.setEnabled(enabled)
        self.next_btn.setEnabled(enabled)

    def open_pdf(self):
        if not self._confirm_discard_changes():
            return
        path, _ = QFileDialog.getOpenFileName(self, "PDF 파일 선택", "", "PDF Files (*.pdf)")
        if not path:
            return
        self.load_pdf(path)

    def merge_multiple_pdfs(self):
        """여러 PDF를 골라 순서를 정한 뒤, 하나로 합친 '새 문서'를 만든다.
        지금 열려 있던 문서를 편집하는 게 아니라 완전히 새로운 맥락에서 시작하는 기능이라,
        병합 결과는 '제목 없음' 상태로 열리고(지금 문서는 닫힘) 저장하면 원하는 위치·이름을
        정하게 된다. 지금 문서에 저장 안 한 편집이 있으면 병합을 확정하는 시점에 저장 여부를 묻는다."""
        start_dir = self.settings.value("merge_dir", "") or (
            os.path.dirname(self.current_file_path) if self.current_file_path else ""
        )
        dialog = MergeDialog(self, self._open_pdf_prompting_password, start_dir)
        try:
            if dialog.exec_() != QDialog.Accepted:
                return
            if dialog.last_dir:
                self.settings.setValue("merge_dir", dialog.last_dir)
            entries = dialog.entries()
            if len(entries) < 2:
                return
            # 병합본이 지금 문서를 갈아끼우므로, 저장 안 한 편집이 있으면 여기서 묻는다
            if not self._confirm_discard_changes():
                return
            self._merge_documents(entries, dialog.last_dir)
        finally:
            dialog.close_all_docs()  # 병합에 쓴/안 쓴 모든 원본 파일 핸들을 확실히 놓아준다

    @staticmethod
    def _normalize_toc(toc):
        """set_toc()가 받아들이는 형태로 북마크 목록을 다듬는다: 첫 항목은 반드시 1단계이고,
        한 항목 만에 두 단계 이상 깊어질 수 없다(원본 PDF의 북마크가 이 규칙을 어기는 경우가 있음)."""
        out = []
        prev = 0
        for lvl, title, page in toc:
            lvl = max(1, min(lvl, prev + 1))
            out.append([lvl, title, page])
            prev = lvl
        return out

    def _merge_documents(self, entries, save_dir: str = ""):
        """entries: [(경로, 열어둔 fitz 문서), ...] 를 순서대로 이어붙여 새 문서로 연다.
        각 원본 파일의 이름이 최상위 북마크가 되고, 그 파일 자체의 북마크는 그 아래로 붙는다."""
        total = len(entries)
        progress = QProgressDialog("병합 준비 중...", "취소", 0, total + 1, self)
        progress.setWindowTitle("PDF 병합")
        attach_paw_bar(progress, self.animal_key)
        progress.setWindowModality(Qt.WindowModal)
        progress.setMinimumDuration(400)
        progress.setValue(0)

        merged = fitz.open()
        toc = []
        try:
            for i, (path, src) in enumerate(entries):
                name = os.path.basename(path)
                progress.setLabelText(f"{i + 1} / {total}: {name} 병합 중...")
                progress.setValue(i)
                QApplication.processEvents()
                if progress.wasCanceled():
                    self.status_label.setText("병합이 취소되었습니다")
                    return
                start = len(merged)
                merged.insert_pdf(src)
                toc.append([1, os.path.splitext(name)[0], start + 1])
                try:
                    for lvl, title, pg in src.get_toc(simple=True):
                        if 1 <= pg <= len(src):
                            toc.append([lvl + 1, title, start + pg])
                except Exception:
                    pass  # 북마크를 못 읽어도 쪽 병합 자체는 계속한다
            progress.setLabelText("문서를 정리하는 중...")
            progress.setValue(total)
            QApplication.processEvents()
            try:
                merged.set_toc(self._normalize_toc(toc))
            except Exception:
                try:
                    merged.set_toc([e for e in toc if e[0] == 1])  # 파일명 북마크만이라도 남긴다
                except Exception:
                    pass
            data = merged.tobytes(garbage=3, deflate=True)
        except Exception as e:
            QMessageBox.warning(self, "병합 실패", f"PDF를 병합하는 중 문제가 발생했습니다.\n\n{e}")
            return
        finally:
            merged.close()

        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            new_doc = fitz.open(stream=data, filetype="pdf")
            self._adopt_new_document(new_doc, None, dirty=True)  # 아직 저장 전 — Ctrl+S로 위치 선택
            # 저장 창이 열릴 때 기본으로 제안할 이름/위치(원본들을 가져온 폴더)
            self._default_save_path = os.path.join(save_dir, "병합본.pdf") if save_dir else "병합본.pdf"
        finally:
            QApplication.restoreOverrideCursor()
        progress.setValue(total + 1)
        # 새 문서를 갈아끼운 직후 화면을 다시 그리는 과정(레이아웃 확정 후 재렌더링 포함)이
        # 상태 표시줄을 자기 기본 문구로 덮어쓰기 때문에, 그것들이 끝난 뒤에 안내를 띄운다.
        # (그 사이 다른 문서로 바뀌었다면 이 안내는 더 이상 맞지 않으니 띄우지 않는다)
        msg = f"{total}개 파일, 총 {len(new_doc)}쪽을 병합했습니다 — 저장하려면 Ctrl+S"
        QTimer.singleShot(400, lambda: self.status_label.setText(msg) if self.doc is new_doc else None)
        QTimer.singleShot(450, lambda: self.show_done_stamp("병합 완료") if self.doc is new_doc else None)

    def dragEnterEvent(self, event):
        urls = event.mimeData().urls()
        if urls and any(u.toLocalFile().lower().endswith(".pdf") or is_hwp_path(u.toLocalFile())
                        or is_image_path(u.toLocalFile())
                        for u in urls):
            event.acceptProposedAction()
            self.drop_hint.show_for(self.animal_key)

    def _end_drop_hint(self):
        self.drop_hint.hide_soft()

    def dragLeaveEvent(self, event):
        self._end_drop_hint()
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        self._end_drop_hint()
        urls = event.mimeData().urls()
        event.acceptProposedAction()
        # 한글 파일이 섞여 있으면 그쪽을 먼저 처리한다(PDF로 변환해서 문서로 연다)
        hwp_paths = [u.toLocalFile() for u in urls if is_hwp_path(u.toLocalFile())]
        if hwp_paths:
            hwp_paths.sort(key=lambda p: os.path.basename(p).lower())
            if len(hwp_paths) == 1:
                self.open_hwp_as_new_document(hwp_paths[0])
            else:
                # 여러 개는 순서·합치기 등을 정해야 하므로 변환 대화상자에 담아서 보여준다
                self.open_hwp_converter_dialog(hwp_paths)
            return
        # 그림 파일: A4 PDF로 묶어 새 문서로 연다 (페이지뷰에 놓으면 '끼워넣기'가 된다)
        img_paths = [u.toLocalFile() for u in urls if is_image_path(u.toLocalFile())]
        if img_paths:
            self.open_images_as_new_document(img_paths)
            return
        for url in urls:
            path = url.toLocalFile()
            if path.lower().endswith(".pdf"):
                if self._confirm_discard_changes():
                    self.load_pdf(path)
                break

    # ---------- 그림 -> PDF ----------
    def _images_to_pdf_with_progress(self, paths):
        """그림 여러 장을 A4 PDF로 바꾼다. 장수가 많으면 진행창을 띄운다(취소 가능).
        반환: (문서, 건너뛴 파일 목록). 취소했으면 (None, [])."""
        paths = sorted(paths, key=lambda p: os.path.basename(p).lower())
        if len(paths) <= 3:                       # 몇 장 안 되면 순식간이라 진행창이 오히려 거슬린다
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                return images_to_pdf(paths)
            finally:
                QApplication.restoreOverrideCursor()

        progress = QProgressDialog("그림을 PDF로 바꾸는 중...", "취소", 0, len(paths), self)
        progress.setWindowTitle("이미지-PDF 변환")
        attach_paw_bar(progress, self.animal_key)
        progress.setWindowModality(Qt.WindowModal)
        progress.setMinimumDuration(700)
        out, skipped = fitz.open(), []
        for i, p in enumerate(paths):
            progress.setLabelText(f"{i + 1} / {len(paths)}장 변환 중...")
            progress.setValue(i)
            QApplication.processEvents()
            if progress.wasCanceled():
                out.close()
                return None, []
            one, sk = images_to_pdf([p])
            skipped += sk
            if len(one):
                out.insert_pdf(one)
            one.close()
        progress.setValue(len(paths))
        return out, skipped

    def _warn_skipped_images(self, skipped):
        if not skipped:
            return
        names = "\n".join(os.path.basename(p) for p in skipped[:8])
        more = f"\n… 외 {len(skipped) - 8}개" if len(skipped) > 8 else ""
        QMessageBox.warning(self, "읽지 못한 그림",
                            f"다음 파일은 그림으로 읽지 못해 건너뛰었습니다.\n\n{names}{more}")

    def insert_images(self, paths, insert_at: int):
        """페이지뷰(썸네일)에 그림을 놓았을 때: A4 PDF로 만들어 지금 문서의
        insert_at 위치에 끼워넣는다(PDF를 놓았을 때와 동일하게 지금 문서는 유지)."""
        if not self.doc:
            return
        made, skipped = self._images_to_pdf_with_progress(paths)
        if made is None:
            return
        count = len(made)
        try:
            if count == 0:
                self._warn_skipped_images(skipped)
                return
            self._snapshot_before_edit()
            insert_at = max(0, min(insert_at, len(self.doc)))
            self.doc.insert_pdf(made, start_at=insert_at)
        except Exception as e:
            QMessageBox.warning(self, "그림 삽입 실패", f"그림을 넣는 중 문제가 발생했습니다.\n\n{e}")
            return
        finally:
            made.close()
        self.selected_pages = set(range(insert_at, insert_at + count))
        self.current_page = insert_at
        self.mark_dirty()
        self.refresh_after_edit()
        self.status_label.setText(f"그림 {count}장을 {insert_at + 1}쪽 자리에 넣었습니다")
        self.show_done_stamp("그림 넣기 완료")
        self._warn_skipped_images(skipped)

    def open_images_as_new_document(self, paths):
        """그림들을 A4 PDF로 묶어 새 문서로 연다(아직 저장 전 상태라 창 제목은 '제목 없음')."""
        if not self._confirm_discard_changes():
            return
        made, skipped = self._images_to_pdf_with_progress(paths)
        if made is None:
            return
        if len(made) == 0:
            made.close()
            self._warn_skipped_images(skipped)
            return
        self._last_open_encrypted = False     # 새로 만든 문서라 암호와는 무관
        self._last_open_password = None
        count = len(made)
        self._adopt_new_document(made, None, dirty=True)
        self.status_label.setText(f"그림 {count}장으로 새 PDF를 만들었습니다 — 저장해 주세요")
        self.show_done_stamp("이미지 변환 완료")
        self._warn_skipped_images(skipped)

    def open_image_to_pdf_dialog(self):
        """메뉴의 [이미지-PDF 변환]: 그림 파일을 골라 A4 PDF 새 문서로 연다."""
        start = self.settings.value("image_dir", "") or (
            os.path.dirname(self.current_file_path) if self.current_file_path else "")
        paths, _ = QFileDialog.getOpenFileNames(
            self, "PDF로 만들 그림 선택", start,
            "그림 파일 (" + " ".join("*" + e for e in IMAGE_EXTS) + ")")
        if not paths:
            return
        self.settings.setValue("image_dir", os.path.dirname(paths[0]))
        self.open_images_as_new_document(paths)

    # ---------- 영역 가리기 모드 ----------
    def set_region_mode(self, on: bool, quiet: bool = False):
        """점선 네모로 영역을 그려 가리는 모드. 단일 보기(F1)에서만 쓸 수 있다 —
        두 쪽·와이드는 화면 좌표를 PDF 좌표로 되돌리는 계산이 페이지마다 달라 안전하지 않다."""
        label = self.page_area.label
        if on and (not self.doc or label._region_map is None):
            self.region_btn.setChecked(False)
            if not quiet:
                QMessageBox.information(self, "영역 가리기",
                                        "영역 가리기는 단일 보기(F1)에서 쓸 수 있습니다.")
            return
        self.region_mode = bool(on)
        label.set_region_mode(self.region_mode)
        self.region_btn.setChecked(self.region_mode)
        if self.region_mode:
            self.status_label.setText("영역 가리기 — 가릴 곳을 끌어서 네모로 그리세요 (ESC로 취소)")
        elif not quiet:
            self.status_label.setText("영역 가리기를 껐습니다")

    def _on_region_drawn(self, box):
        """네모를 다 그렸을 때: 색을 고르고 그 영역의 내용을 지운다."""
        fill = self._ask_redact_fill()
        if fill is None:
            return
        self._snapshot_before_edit()
        try:
            redact_areas(self.doc, [box], fill=fill)
        except Exception as e:
            QMessageBox.warning(self, "가리기 실패", f"그 부분을 가리지 못했습니다.\n\n{e}")
            return
        self._word_cache.clear()
        self.set_region_mode(False, quiet=True)
        self.mark_dirty()
        self.refresh_after_edit()
        self.status_label.setText("영역을 가렸습니다 — 저장해야 파일에 남습니다")
        self.show_done_stamp("가리기 완료")

    # ---------- 가리기 / 지우기 / 글자 바꾸기 ----------
    def _show_page_context_menu(self, global_pos):
        """문서 화면에서 오른쪽 클릭했을 때의 메뉴. 글자를 드래그로 선택해 둔 상태에서만 쓸 수 있다."""
        label = self.page_area.label
        menu = QMenu(self)
        if label.has_text_selection() and label.selected_pdf_rects():
            menu.addAction("선택한 글자 복사\tCtrl+C", label.copy_selected_text)
            menu.addSeparator()
            menu.addAction("선택한 부분 가리기...", lambda: self.redact_selection("hide"))
            menu.addAction("선택한 글자 지우기", lambda: self.redact_selection("erase"))
            menu.addAction("선택한 글자 바꾸기...", lambda: self.redact_selection("replace"))
        else:
            guide = menu.addAction("글자를 드래그로 선택한 뒤 오른쪽 클릭하세요")
            guide.setEnabled(False)
        menu.exec_(global_pos)

    def _ask_redact_fill(self):
        """가릴 때 어떤 색으로 덮을지 묻는다. 반환: "auto" / (r,g,b) / None(취소)."""
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Question)
        box.setWindowTitle("가리기")
        box.setText("어떤 색으로 가릴까요?")
        box.setInformativeText("선택한 부분의 내용은 문서에서 실제로 지워집니다.\n"
                               "가린 뒤에는 복사하거나 검색해도 나오지 않습니다.")
        auto = box.addButton("주변 배경색", QMessageBox.AcceptRole)
        white = box.addButton("흰색", QMessageBox.AcceptRole)
        black = box.addButton("검정", QMessageBox.AcceptRole)
        box.addButton("취소", QMessageBox.RejectRole)
        box.setDefaultButton(auto)
        box.exec_()
        clicked = box.clickedButton()
        if clicked is auto:
            return "auto"
        if clicked is white:
            return (1.0, 1.0, 1.0)
        if clicked is black:
            return (0.0, 0.0, 0.0)
        return None

    def redact_selection(self, mode: str):
        """선택한 글자를 가리거나(hide) 지우거나(erase) 다른 글자로 바꾼다(replace)."""
        if not self.doc:
            return
        label = self.page_area.label
        items = [it for it in label.selected_pdf_rects() if it[1]]
        if not items:
            return

        fill, new_text, fontname = None, None, "helv"
        fontsize, text_color, origin = None, (0, 0, 0), None
        if mode == "hide":
            fill = self._ask_redact_fill()
            if fill is None:
                return
        elif mode == "replace":
            # 원래 글자의 크기·색·글꼴 계열을 읽어 창의 기본값으로 쓴다 (주변과 맞추기 쉽도록)
            page_idx, box = items[0]
            style = text_style_at(self.doc[page_idx], fitz.Rect(*box)) or {}
            dlg = ReplaceTextDialog(self, label.selected_text(), style)
            if dlg.exec_() != QDialog.Accepted or not dlg.new_text().strip():
                return
            new_text, fontname = dlg.new_text(), dlg.fontname()
            fontsize, text_color, fill = dlg.font_size(), dlg.text_color(), "auto"
            origin = style.get("origin") or (box[0], box[3])

        self._snapshot_before_edit()
        try:
            if mode == "replace":
                replace_text_area(self.doc, items, new_text, fontname, fontsize,
                                  text_color, origin, fill=fill)
                count = len(items)
            else:
                count = redact_areas(self.doc, items, fill=fill)
        except Exception as e:
            QMessageBox.warning(self, "처리 실패", f"선택한 부분을 처리하지 못했습니다.\n\n{e}")
            return
        self._word_cache.clear()          # 글자가 바뀌었으니 단어 좌표 캐시를 버린다
        label.clear_text_selection()
        self.mark_dirty()
        self.refresh_after_edit()
        done = {"hide": "가리기", "erase": "지우기", "replace": "글자 바꾸기"}[mode]
        self.status_label.setText(f"{count}곳에 {done}를 적용했습니다 — 저장해야 파일에 남습니다")
        self.show_done_stamp(f"{done} 완료")

    # ---------- 쪽 번호 넣기 ----------
    def open_page_number_dialog(self):
        """메뉴의 [쪽 번호 넣기]: 인쇄할 때만 덧씌우던 번호를 문서에 실제로 써 넣는다.
        (저장해야 파일에 남고, 실행취소로 되돌릴 수 있다)"""
        if not self.doc:
            return
        selected_1indexed = {p + 1 for p in self.selected_pages}
        dlg = PageNumberStampDialog(self, len(self.doc), bool(selected_1indexed), self.settings)
        if dlg.exec_() != QDialog.Accepted:
            return
        wanted = dlg.get_page_list(self.current_page + 1, selected_1indexed)
        pages = [p - 1 for p in wanted if 1 <= p <= len(self.doc)]
        if not pages:
            QMessageBox.information(self, "쪽 번호 넣기", "번호를 넣을 쪽이 없습니다.")
            return
        dlg.remember(self.settings)
        self._snapshot_before_edit()
        try:
            stamp_page_numbers(self.doc, pages, dlg.position(), dlg.number_format(),
                               dlg.fontname(), dlg.font_size(), dlg.margin(), dlg.start_number())
        except Exception as e:
            QMessageBox.warning(self, "쪽 번호 넣기 실패", f"번호를 넣지 못했습니다.\n\n{e}")
            return
        self.mark_dirty()
        self.refresh_after_edit()
        self.status_label.setText(f"{len(pages)}쪽에 번호를 넣었습니다 — 저장해야 파일에 남습니다")
        self.show_done_stamp("쪽 번호 넣기 완료")

    # ---------- PDF 용량 줄이기 ----------
    def _encryption_args_for_copy(self) -> dict:
        """'메모리 복사본을 새 파일로 저장'할 때 쓸 암호 인자.
        tobytes()로 뜬 복사본에는 원본의 암호 정보가 따라오지 않으므로, PDF_ENCRYPT_KEEP은
        여기서는 '암호 없음'이 되어 버린다. 그래서 열 때 받아 둔 암호로 직접 다시 건다."""
        if not self._doc_was_encrypted or not self._doc_password:
            return {}
        return {"encryption": fitz.PDF_ENCRYPT_AES_256,
                "user_pw": self._doc_password, "owner_pw": self._doc_password,
                "permissions": self._doc_permissions if self._doc_permissions is not None else -1}

    def open_compress_dialog(self):
        """메뉴의 [PDF 용량 줄이기]: 지금 문서를 작게 만들어 **새 파일**로 저장한다.
        원본 파일도, 지금 열려 있는 문서도 건드리지 않는다(복사본에서 작업)."""
        if not self.doc:
            return
        if self._doc_was_encrypted and not self._doc_password:
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Warning)
            box.setWindowTitle("암호 보호 해제")
            box.setText("이 PDF는 암호로 보호된 파일이었습니다.\n"
                        "용량을 줄여 저장하면 보호가 풀린 상태로 저장됩니다. 계속할까요?")
            go = box.addButton("계속", QMessageBox.AcceptRole)
            box.addButton("취소", QMessageBox.RejectRole)
            box.setDefaultButton(go)
            box.exec_()
            if box.clickedButton() is not go:
                return

        dlg = CompressDialog(self)
        if dlg.exec_() != QDialog.Accepted:
            return

        base = self.current_file_path or "untitled.pdf"
        stem = os.path.splitext(os.path.basename(base))[0]
        folder = os.path.dirname(base)
        default = os.path.join(folder, f"{stem}_작게.pdf") if folder else f"{stem}_작게.pdf"
        target, _ = QFileDialog.getSaveFileName(self, "용량 줄인 파일 저장", default, "PDF Files (*.pdf)")
        if not target:
            return
        if self.current_file_path and os.path.abspath(target) == os.path.abspath(self.current_file_path):
            QMessageBox.warning(self, "같은 파일",
                                "원본과 같은 파일에는 저장할 수 없습니다.\n다른 이름을 지정해 주세요.")
            return

        progress = QProgressDialog("용량을 줄이는 중...", None, 0, 0, self)  # 중간에 멈출 수 없는 작업이라 취소 버튼 없음
        progress.setWindowTitle("PDF 용량 줄이기")
        attach_paw_bar(progress, self.animal_key)
        progress.setWindowModality(Qt.WindowModal)
        progress.setMinimumDuration(0)
        progress.show()
        QApplication.processEvents()

        work = None
        try:
            # 지금 편집 상태 그대로 복사본을 뜬다. before는 '그냥 저장했을 때의 크기'로,
            # 줄어든 정도를 같은 기준으로 비교하기 위한 값이다.
            raw = self.doc.tobytes(deflate=True)
            before = len(raw)
            work = fitz.open("pdf", raw)

            dpi, quality = dlg.image_setting()
            if dpi:
                progress.setLabelText("그림을 다시 압축하는 중...")
                QApplication.processEvents()
                # dpi_target은 dpi_threshold보다 작아야 한다 — 설정값보다 '뚜렷하게' 높은 그림만 줄인다
                work.rewrite_images(dpi_threshold=int(dpi * 1.1) + 1, dpi_target=dpi,
                                    quality=quality, lossy=True)
            if dlg.subset_fonts_on():
                progress.setLabelText("글꼴을 줄이는 중...")
                QApplication.processEvents()
                work.subset_fonts()
            progress.setLabelText("저장하는 중...")
            QApplication.processEvents()
            work.save(target, **dlg.save_args(), **self._encryption_args_for_copy())
        except Exception as e:
            progress.close()
            QMessageBox.warning(self, "용량 줄이기 실패",
                                f"파일을 만들지 못했습니다.\n\n{e}")
            return
        finally:
            if work is not None:
                work.close()
        progress.close()

        after = os.path.getsize(target)
        if after < before:
            headline = f"{format_bytes(before)} → {format_bytes(after)}   ({(1 - after / before) * 100:.0f}% 줄었습니다)"
        else:
            headline = (f"{format_bytes(before)} → {format_bytes(after)}\n"
                        "더 줄어들지 않았습니다. 이미 잘 압축된 문서이거나, 글자 위주라 줄일 그림이 없는 경우입니다.")
        self.status_label.setText(f"용량 줄이기 완료 — {os.path.basename(target)}")
        self.show_done_stamp("용량 줄이기 완료")

        box = QMessageBox(self)
        box.setIcon(QMessageBox.Information)
        box.setWindowTitle("용량 줄이기 완료")
        box.setText(headline)
        box.setInformativeText(target)
        open_btn = box.addButton("줄인 파일 열기", QMessageBox.AcceptRole)
        box.addButton("닫기", QMessageBox.RejectRole)
        box.exec_()
        if box.clickedButton() is open_btn and self._confirm_discard_changes():
            self.load_pdf(target)

    # ---------- HWP / HWPX -> PDF ----------
    def open_hwp_converter_dialog(self, initial_paths=None):
        """메뉴의 [HWP-PDF 변환]: 한글 파일 여러 개를 PDF로 바꾸는 대화상자를 연다."""
        if not isinstance(initial_paths, (list, tuple)):  # 메뉴 클릭 시 checked(bool)가 넘어올 수 있음
            initial_paths = None
        start_dir = self.settings.value("hwp_dir", "") or (
            os.path.dirname(self.current_file_path) if self.current_file_path else "")
        dlg = HwpToPdfDialog(self, self.settings, initial_paths, start_dir)
        dlg.exec_()
        if dlg.last_dir:
            self.settings.setValue("hwp_dir", dlg.last_dir)

    def _convert_hwp_files_to_temp(self, paths):
        """hwp/hwpx 파일들을 임시 폴더의 PDF로 변환한다(진행창 + 취소 가능, 화면은 안 얼음).
        반환: (임시폴더, [변환된 PDF 경로 또는 None, ...]). 실패 안내는 여기서 띄운다.
        임시폴더는 쓰고 나서 호출한 쪽이 shutil.rmtree로 지운다."""
        tmpdir = tempfile.mkdtemp(prefix="mongpdf_hwp_")
        jobs = []
        for i, src in enumerate(paths):
            stem = os.path.splitext(os.path.basename(src))[0]
            jobs.append((src, os.path.join(tmpdir, f"{i:03d}_{stem}.pdf")))

        worker = HwpConvertWorker(
            jobs, visible=self.settings.value("hwp_show_window", False, type=bool),
            overwrite=True, parent=self)
        results = {}
        errors = {"fatal": None}
        progress = QProgressDialog("한글 문서를 PDF로 변환하는 중...", "취소", 0,
                                   len(jobs) if len(jobs) > 1 else 0, self)
        progress.setWindowTitle("HWP-PDF 변환")
        attach_paw_bar(progress, self.animal_key)
        progress.setWindowModality(Qt.WindowModal)
        progress.setMinimumDuration(0)
        progress.setAutoClose(False)
        progress.setAutoReset(False)
        progress.canceled.connect(worker.cancel)
        worker.file_started.connect(lambda i: progress.setLabelText(
            f"한글 문서를 PDF로 변환하는 중... ({i + 1}/{len(jobs)})\n{os.path.basename(paths[i])}"))
        worker.file_finished.connect(lambda i, st, msg: (
            results.__setitem__(i, (st, msg)),
            progress.setValue(len(results)) if len(jobs) > 1 else None))
        worker.fatal.connect(lambda m: errors.__setitem__("fatal", m))
        loop = QEventLoop()
        worker.finished.connect(loop.quit)
        progress.show()
        worker.start()
        loop.exec_()
        worker.wait()
        progress.close()
        progress.deleteLater()

        if errors["fatal"]:
            QMessageBox.warning(self, "HWP-PDF 변환", errors["fatal"])
            return tmpdir, [None] * len(paths)
        out = []
        fails = []
        for i, (src, dst) in enumerate(jobs):
            st, msg = results.get(i, ("skip", "취소됨"))
            if st == "ok":
                out.append(dst)
            else:
                out.append(None)
                if st == "fail":
                    fails.append(f"{os.path.basename(src)}: {msg}")
        if fails:
            QMessageBox.warning(
                self, "HWP-PDF 변환",
                "다음 파일을 변환하지 못했습니다.\n\n" + "\n".join(fails) +
                "\n\n한글 창에 보안 확인창이 떠 있었다면, [HWP-PDF 변환] 대화상자에서 "
                "'변환 중 한글 창 표시'를 켜고 다시 시도해 보세요.")
        return tmpdir, out

    def open_hwp_as_new_document(self, hwp_path: str):
        """한글 파일 하나를 PDF로 변환해서 '새 문서'로 연다(지금 문서는 닫힘).
        변환 결과는 임시로만 만들어 두고 '제목 없음(저장 전)' 상태로 열리며, 저장하면
        원본 한글 파일과 같은 폴더·같은 이름의 .pdf가 기본값으로 제안된다."""
        if not self._confirm_discard_changes():
            return
        tmpdir, outs = self._convert_hwp_files_to_temp([hwp_path])
        try:
            if not outs[0]:
                return
            new_doc = self._open_pdf_prompting_password(outs[0])
            if new_doc is None:
                return
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                self._adopt_new_document(new_doc, None, dirty=True)
                self._default_save_path = os.path.splitext(hwp_path)[0] + ".pdf"
            finally:
                QApplication.restoreOverrideCursor()
            msg = f"'{os.path.basename(hwp_path)}'를 PDF로 변환했습니다 — 저장하려면 Ctrl+S"
            QTimer.singleShot(400, lambda: self.status_label.setText(msg) if self.doc is new_doc else None)
            QTimer.singleShot(450, lambda: self.show_done_stamp("변환 완료") if self.doc is new_doc else None)
        finally:
            shutil.rmtree(tmpdir, ignore_errors=True)  # 문서는 메모리에서 열었으므로 임시 파일은 바로 지워도 됨

    def insert_hwp_files(self, hwp_paths, insert_at: int):
        """페이지뷰(썸네일)에 한글 파일을 놓았을 때: PDF로 변환해서 지금 문서의 insert_at
        위치에 끼워넣는다(PDF를 놓았을 때와 동일하게, 지금 문서는 유지)."""
        if not self.doc:
            return
        tmpdir, outs = self._convert_hwp_files_to_temp(hwp_paths)
        try:
            for pdf in outs:
                if not pdf or not self.doc:
                    continue
                before = len(self.doc)
                self.insert_external_pdf(pdf, insert_at)
                insert_at += len(self.doc) - before
        finally:
            shutil.rmtree(tmpdir, ignore_errors=True)

    def _open_pdf_prompting_password(self, path: str):
        """path의 PDF를 열어서 반환한다.
        손상되었거나 열 수 없는 파일이면 경고창을 띄우고 None을 반환.
        암호로 보호된 파일이면 암호 입력창을 띄워 인증까지 마친 뒤 반환하고,
        사용자가 입력을 취소하면 None을 반환한다(호출부의 커서 복원은 각자 책임진다).

        파일을 경로로 직접 열면(fitz.open(path)) 문서를 닫을 때까지 원본 파일의 OS
        핸들을 계속 붙잡고 있어서, Windows에서는 그동안 그 파일의 이름 변경·이동·삭제가
        막힌다. 대신 파일 내용을 메모리로 한 번에 읽어들인 뒤 그 메모리로부터 열면,
        읽자마자 원본 파일은 완전히 놓여나서 문서가 열려 있는 동안에도 자유롭게
        다룰 수 있다 — Sumatra PDF 등 가벼운 뷰어들이 쓰는 방식과 같다."""
        self._last_open_password = None
        self._last_open_encrypted = False
        try:
            with open(path, "rb") as f:
                data = f.read()
            doc = fitz.open(stream=data, filetype="pdf")
            # fitz.open은 손상된 파일도 일단 "열림" 상태로 반환하는 경우가 있어서,
            # 페이지 수를 실제로 확인해봐야 진짜 열리는 파일인지 확실히 알 수 있다.
            _ = len(doc)
        except Exception as e:
            QMessageBox.warning(
                self, "파일 열기 실패",
                f"PDF 파일을 여는 중 문제가 발생했습니다.\n{path}\n\n{e}\n\n"
                "파일이 손상되었거나, 다른 프로그램에서 사용 중일 수 있습니다."
            )
            return None

        # 암호로 보호된 PDF: fitz.open() 자체는 성공하지만(파일 구조 확인 정도는 됨),
        # 실제 내용(페이지 렌더링, 텍스트 등)에 접근하려면 먼저 암호 인증을 통과해야 한다.
        # is_encrypted는 인증에 성공하면 False로 바뀌므로, 인증 상태 확인에 이 값을 쓴다
        # (needs_pass는 "원래 암호가 걸려 있던 파일인지"를 나타낼 뿐, 인증 후에도 값이 안 바뀜).
        # 주의: doc.needs_pass는 절대 읽지 말 것. PyMuPDF 2.1(MuPDF 1.28.6)에서 인증을 마친 뒤
        # 이 값을 읽으면 인증 상태가 풀려버려서, 이후 모든 페이지의 글자가 빈 것으로 나온다.
        # (재현 확인: 인증 → needs_pass 읽기 → get_text()가 전부 빈 문자열)
        self._last_open_encrypted = bool(doc.is_encrypted)
        if doc.is_encrypted:
            first_try = True
            while doc.is_encrypted:
                prompt = (
                    "이 PDF는 암호로 보호되어 있습니다.\n암호를 입력하세요:"
                    if first_try else
                    "암호가 올바르지 않습니다. 다시 입력하세요:"
                )
                password, ok = QInputDialog.getText(
                    self, "암호 입력", prompt, QLineEdit.Password
                )
                if not ok:
                    doc.close()
                    return None  # 사용자가 취소
                first_try = False
                # authenticate()는 실패 시 0, 성공 시 그 외의 값(권한 종류)을 반환한다.
                if doc.authenticate(password):
                    self._last_open_password = password
                    break
        return doc

    def load_pdf(self, path: str):
        if not os.path.isfile(path):
            QMessageBox.warning(self, "파일 열기 실패", f"파일을 찾을 수 없습니다.\n{path}")
            return

        # 파일이 손상됐는지/암호가 걸려있는지 확인하는 과정(암호 입력 대기 포함)은 커서를
        # 굳이 모래시계로 바꿔둘 필요가 없다 — 실제로 문서를 불러와 화면에 준비하는
        # 아래 단계부터 "로딩 중"임을 보여준다.
        new_doc = self._open_pdf_prompting_password(path)
        if new_doc is None:
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        self._adopt_new_document(new_doc, path, dirty=False)
        QApplication.restoreOverrideCursor()

    def _adopt_new_document(self, new_doc, file_path, dirty: bool = False):
        """새로 열었거나 만든 문서(new_doc)를 지금 문서로 교체하고, 관련 상태를 전부
        초기화한다. PDF 열기·여러 PDF 병합 등 '문서 전체를 새로 갈아끼우는' 모든 경로가
        공통으로 쓴다. file_path가 None이면(예: 병합 직후, 아직 저장 전) 창 제목에
        파일명 대신 '제목 없음'으로 표시된다."""
        if self.doc:
            self.doc.close()
        self.doc = new_doc
        self.current_file_path = file_path
        self._dirty = dirty
        self._default_save_path = None
        # 원본이 암호로 보호돼 있었다면 그 사실과 암호를 기억해둔다 (저장할 때 그대로 다시 건다)
        self._doc_was_encrypted = self._last_open_encrypted
        self._doc_password = self._last_open_password
        self._doc_permissions = new_doc.permissions if self._doc_was_encrypted else None
        self._undo_stack = []
        self._redo_stack = []
        self._page_clipboard = None
        self._clipboard_mode = None
        self._word_cache = {}
        self._link_cache = {}
        self._current_search_match = None
        # 이전 파일 기준으로 만들어져 있던 페이지 썸네일은 지금 무효 — 진행 중이던 예약 배치도
        # 무시하도록 세대를 올리고 비워둔다. (패널이 이미 펼쳐진 채로 [페이지] 탭을 보고 있었다면
        # 곧이어 load_bookmarks -> _maybe_build_thumbnails가 새 문서 기준으로 즉시 다시 그린다.
        # 접혀 있었다면 다음에 펼칠 때 그 시점 문서로 새로 만들어진다.)
        self.thumbnail_panel._build_generation += 1
        self.thumbnail_panel._clear_widgets()
        self.current_page = 0
        self._row_anchor = 0
        self.zoom = MIN_ZOOM
        self.set_nav_enabled(True)
        # 문서를 여는 동안 창/스플리터 레이아웃이 여러 번 들썩이는데, 그 과정에서
        # Two 자동전환 검사가 잘못 걸리지 않도록 잠깐(0.8초) 쉬게 한다.
        self._suppress_auto_switch = True
        QTimer.singleShot(800, lambda: setattr(self, "_suppress_auto_switch", False))
        self._update_window_title()
        self._sync_menu_actions_enabled()
        self.load_bookmarks()  # 북마크 유무에 따라 토글 버튼 표시 여부까지 여기서 결정됨
        self._position_bookmark_toggle()
        # 북마크 패널이 새로 나타나거나 사라지면서 스플리터 레이아웃이 바뀔 수 있으므로,
        # 그 레이아웃이 확정된 뒤에 렌더링해야 뷰 폭을 정확히 계산해 스크롤이 생기지 않는다.
        QTimer.singleShot(0, self.render_current_page)

    def load_bookmarks(self):
        self.bookmark_tree.clear()
        toc = self.doc.get_toc()  # [[level, title, page_number], ...] (page_number는 1부터 시작)
        has_bookmarks = bool(toc)

        if has_bookmarks:
            stack = []  # (level, QTreeWidgetItem)
            for level, title, page_number in toc:
                item = QTreeWidgetItem([title])
                item.setData(0, Qt.UserRole, page_number)
                while stack and stack[-1][0] >= level:
                    stack.pop()
                if stack:
                    stack[-1][1].addChild(item)
                else:
                    self.bookmark_tree.addTopLevelItem(item)
                stack.append((level, item))
            self.bookmark_tree.expandAll()

        # 왼쪽 패널(북마크/페이지 스위치)은 북마크 유무와 무관하게 문서만 열려 있으면 항상 사용 가능
        # — 페이지 썸네일 뷰는 북마크가 없는 문서에서도 유용하기 때문.
        # 다만 문서를 "새로" 열 때의 초기 상태는 북마크 유무에 따라 다르게 시작한다:
        #  - 북마크가 있으면: 패널을 펼친 채로 북마크 목록을 먼저 보여줌
        #  - 북마크가 없으면: 패널은 접어둔 채로 시작하고(내용은 미리 [페이지] 뷰로 맞춰둠),
        #    사용자가 펼치기 스위치를 누르는 순간 바로 페이지 썸네일이 나오도록 함
        # (스플리터 크기를 먼저 확정한 뒤에 뷰를 전환해야, set_side_panel_view 안에서
        #  "패널이 지금 실제로 펼쳐져 있는가"를 정확히 판단해서 불필요한 썸네일 생성을 피할 수 있다)
        self.side_panel.show()
        self.bookmark_toggle_btn.show()
        self.empty_view.hide()
        self._refresh_friend_widget()
        if has_bookmarks:
            self._set_toggle_arrow("left")
            self.splitter.setSizes([self._bookmark_saved_width, self._fixed_page_width])
        else:
            self._set_toggle_arrow("right")
            total = sum(self.splitter.sizes())
            self.splitter.setSizes([0, total])
            self._fixed_page_width = total
        if self.view_mode == "single":
            self.selected_pages = {self.current_page}  # Single: 지금 보는 쪽 = 선택된 쪽
        # 문서를 열면 항상 '문서 영역 중심'으로 시작: 키보드 포커스를 문서 영역에 두고 방향키는 쪽 넘기기
        self._kb_target = "doc"
        self.page_area.setFocus()
        self.set_side_panel_view("bookmark" if has_bookmarks else "page")

    def jump_to_bookmark(self, item, column):
        page_number = item.data(0, Qt.UserRole)
        if page_number is None:
            return
        self._navigate_to(page_number - 1)

    def go_to_page_from_input(self):
        if not self.doc:
            return
        text = self.page_input.text().strip()
        if not text:
            return
        self._navigate_to(int(text) - 1)
        self.page_input.clear()

    # ---------- 텍스트 검색 ----------
    def focus_search(self):
        """Ctrl+F: 커서를 곧바로 검색란으로 옮기고, 이미 적힌 검색어는 선택해 바로 덮어쓸 수 있게 한다."""
        self.search_input.setFocus(Qt.ShortcutFocusReason)
        self.search_input.selectAll()

    def find_next_match(self):
        """검색창에서 Enter — 지금 위치 다음(문서 끝까지 가면 처음으로 순환)의 첫 매치를 찾아 이동한다.
        전체 문서를 미리 다 훑어서 목록으로 만들어두지 않고, 브라우저의 Ctrl+F처럼 그때그때
        한 건씩만 찾는다 — 이래야 대용량 문서에서도 검색 시작이 항상 즉각적이다."""
        query = self.search_input.text().strip()
        if not query or not self.doc:
            return
        n = len(self.doc)

        if query != self._search_query:
            # 새로운 검색어 — 지금 페이지부터 새로 찾기 시작
            self._search_query = query
            self._search_page_idx = self.current_page
            self._search_match_idx = -1

        # 1) 지금 찾고 있던 페이지에 이어서 다음 매치가 더 있는지 먼저 확인
        try:
            rects = self.doc[self._search_page_idx].search_for(query)
        except Exception:
            rects = []
        next_idx = self._search_match_idx + 1
        if rects and next_idx < len(rects):
            self._search_match_idx = next_idx
            self._set_search_match(self._search_page_idx, rects[next_idx])
            return

        # 2) 없으면 다음 페이지부터 순서대로(끝까지 가면 처음으로 되돌아와서) 찾는다
        for step in range(1, n + 1):
            page_idx = (self._search_page_idx + step) % n
            try:
                rects = self.doc[page_idx].search_for(query)
            except Exception:
                rects = []
            if rects:
                self._search_page_idx = page_idx
                self._search_match_idx = 0
                self._set_search_match(page_idx, rects[0])
                return

        # 어디에도 없음 — render_current_page()가 상태표시줄을 자기 기본 메시지로 다시 덮어쓰므로,
        # 안내 메시지는 반드시 그 뒤에 설정해야 한다.
        self._current_search_match = None
        self.render_current_page()
        self.status_label.setText(f"'{query}' 검색 결과가 없습니다")

    def _set_search_match(self, page_idx: int, rect_pt):
        self._current_search_match = (page_idx, rect_pt)
        self._navigate_to(page_idx)  # 내부에서 render_current_page()까지 호출됨
        self.status_label.setText(f"'{self._search_query}' 찾음 — {page_idx + 1}쪽")

    # ---------- 페이지 편집: 복사 / 잘라내기 / 붙여넣기 / 순서 이동 ----------
    def handle_ctrl_c(self):
        """Ctrl+C는 상황에 따라 다르게 동작한다:
        - 문서 뷰에서 텍스트를 드래그로 선택해둔 상태면 그 텍스트를 클립보드로 복사
        - 그게 아니면(페이지 썸네일을 선택해둔 상태 등) 기존처럼 페이지 자체를 복사"""
        label = self.page_area.label
        if label.has_text_selection():
            label.copy_selected_text()
            self.status_label.setText("선택한 텍스트를 복사했습니다")
        else:
            self.copy_selected_pages()

    def copy_selected_pages(self):
        if not self.doc or not self.selected_pages:
            return
        indices = sorted(self.selected_pages)
        clip = fitz.open()
        for i in indices:
            clip.insert_pdf(self.doc, from_page=i, to_page=i)
        self._page_clipboard = clip
        self._clipboard_mode = "copy"
        self.status_label.setText(f"{len(indices)}쪽 복사됨 — 페이지를 선택하고 Ctrl+V로 붙여넣으세요")

    def cut_selected_pages(self):
        if not self.doc or not self.selected_pages:
            return
        if len(self.selected_pages) >= len(self.doc):
            # 전부 잘라내면 0쪽짜리 문서가 되는데, 그 상태에서는 저장·실행취소·닫기가 모두
            # 동작하지 않는다(PDF는 최소 한 쪽이 있어야 한다). 삭제와 같은 기준으로 막는다.
            QMessageBox.warning(self, "잘라내기 불가",
                                "문서의 모든 페이지를 잘라낼 수는 없습니다. 최소 한 쪽은 남아 있어야 합니다.")
            return
        self._snapshot_before_edit()
        indices = sorted(self.selected_pages)
        clip = fitz.open()
        for i in indices:
            clip.insert_pdf(self.doc, from_page=i, to_page=i)
        self._page_clipboard = clip
        self._clipboard_mode = "cut"
        for i in reversed(indices):
            self.doc.delete_page(i)
        self.selected_pages = set()
        self.current_page = max(0, min(self.current_page, len(self.doc) - 1))
        self.mark_dirty()
        self.refresh_after_edit()
        self.status_label.setText(f"{len(indices)}쪽 잘라내기됨 — 페이지를 선택하고 Ctrl+V로 붙여넣으세요")

    def delete_selected_pages(self):
        """잘라내기와 달리 클립보드에 담지 않고 선택된 페이지를 그냥 삭제한다."""
        if not self.doc or not self.selected_pages:
            return
        if len(self.selected_pages) >= len(self.doc):
            QMessageBox.warning(self, "삭제 불가", "문서의 모든 페이지를 지울 수는 없습니다. 최소 한 쪽은 남아 있어야 합니다.")
            return

        count = len(self.selected_pages)
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Question)
        box.setWindowTitle("페이지 삭제")
        box.setText(f"선택한 {count}쪽을 삭제하시겠습니까?")
        yes_btn = box.addButton("예", QMessageBox.YesRole)
        box.addButton("아니요", QMessageBox.NoRole)
        box.setDefaultButton(yes_btn)
        box.exec_()
        if box.clickedButton() is not yes_btn:
            return

        self._snapshot_before_edit()
        indices = sorted(self.selected_pages)
        for i in reversed(indices):
            self.doc.delete_page(i)
        self.selected_pages = set()
        self.current_page = max(0, min(self.current_page, len(self.doc) - 1))
        self.mark_dirty()
        self.refresh_after_edit()
        self.status_label.setText(f"{count}쪽 삭제됨")

    def paste_pages(self):
        if not self.doc or self._page_clipboard is None or len(self._page_clipboard) == 0:
            return
        self._snapshot_before_edit()
        # 임의의 페이지를 클릭(선택)한 뒤 Ctrl+V를 누르면 그 페이지 뒤에 붙는다.
        # 아무것도 선택돼 있지 않으면 현재 보고 있는 페이지 뒤에 붙는다.
        insert_at = (max(self.selected_pages) + 1) if self.selected_pages else self.current_page + 1
        count = len(self._page_clipboard)
        self.doc.insert_pdf(self._page_clipboard, start_at=insert_at)
        self.selected_pages = set(range(insert_at, insert_at + count))
        self.current_page = insert_at
        if self._clipboard_mode == "cut":
            # 잘라내기는 한 번 붙여넣으면 소진 — 다시 붙이려면 새로 복사/잘라내기해야 함(일반적인 편집기 동작)
            self._page_clipboard = None
            self._clipboard_mode = None
        self.mark_dirty()
        self.refresh_after_edit()
        self.status_label.setText(f"{count}쪽 붙여넣기됨")

    def insert_blank_page(self, after_index: int):
        """after_index 페이지 바로 뒤에 빈 페이지를 한 장 끼워넣는다.
        새 페이지 크기는 기준이 된 페이지와 동일하게 맞춘다(문서마다 페이지 크기가
        다를 수 있으므로, 지금 선택된 페이지 크기를 그대로 따라가는 게 자연스럽다)."""
        if not self.doc:
            return
        after_index = max(0, min(after_index, len(self.doc) - 1))
        ref_page = self.doc[after_index]
        width, height = ref_page.rect.width, ref_page.rect.height
        if width <= 0 or height <= 0:
            width, height = 595, 842  # A4 기본값 (혹시 모를 이상치 대비)

        self._snapshot_before_edit()
        insert_at = after_index + 1
        self.doc.new_page(pno=insert_at, width=width, height=height)
        self.selected_pages = {insert_at}
        self.current_page = insert_at
        self.mark_dirty()
        self.refresh_after_edit()
        self.status_label.setText(f"{insert_at + 1}번째 자리에 빈 페이지를 추가했습니다")

    def insert_external_pdf(self, path: str, insert_at: int):
        """페이지뷰에 다른 PDF 파일을 드래그해서 놓았을 때, 그 파일의 모든 페이지를
        지금 열려 있는 문서의 insert_at 위치에 통째로 끼워넣는다.
        (파일 열기와 달리 지금 문서는 그대로 유지되고, 새 파일의 내용만 추가됨)"""
        if not self.doc:
            return
        src = self._open_pdf_prompting_password(path)
        if src is None:
            return
        if len(src) == 0:
            src.close()
            return

        self._snapshot_before_edit()
        insert_at = max(0, min(insert_at, len(self.doc)))
        count = len(src)
        try:
            self.doc.insert_pdf(src, start_at=insert_at)
        except Exception as e:
            QMessageBox.warning(
                self, "파일 삽입 실패",
                f"PDF 내용을 삽입하는 중 문제가 발생했습니다.\n{path}\n\n{e}"
            )
            return
        finally:
            src.close()  # 예외가 나더라도 원본 파일 핸들은 반드시 닫는다(파일 잠김 방지)
        self.selected_pages = set(range(insert_at, insert_at + count))
        self.current_page = insert_at
        self.mark_dirty()
        self.refresh_after_edit()
        self.status_label.setText(
            f"'{os.path.basename(path)}' {count}쪽을 {insert_at + 1}번째 자리에 끼워넣었습니다"
        )

    def move_pages(self, indices, insert_before: int) -> int:
        """indices(문서 내 0-index 페이지들)를 insert_before 위치 앞으로 옮긴다.
        반환값: 이동한 페이지 묶음의 새 시작 인덱스."""
        self._snapshot_before_edit()
        indices = sorted(indices)
        temp = fitz.open()
        for i in indices:
            temp.insert_pdf(self.doc, from_page=i, to_page=i)
        removed_before_insert = len([i for i in indices if i < insert_before])
        for i in reversed(indices):
            self.doc.delete_page(i)
        new_pos = insert_before - removed_before_insert
        self.doc.insert_pdf(temp, start_at=new_pos)
        temp.close()
        self.mark_dirty()
        return new_pos

    def refresh_after_edit(self):
        """페이지 구성이 바뀐 뒤(잘라내기/붙여넣기/순서 변경) 썸네일과 문서 화면을 다시 그린다.
        패널이 지금 화면에 펼쳐져 보이는 중이면 바로 새로 그리고, 접혀 있으면 지금 다시 그릴
        필요 없이 비워만 두었다가 다음에 펼칠 때 그 시점 문서 상태로 새로 만든다."""
        if not self.doc:
            return
        self.current_page = max(0, min(self.current_page, len(self.doc) - 1))
        self._row_anchor = self.current_page
        self._word_cache = {}  # 페이지 순서가 바뀌었을 수 있으니 캐시된 단어 좌표는 폐기
        self._link_cache = {}  # 링크 좌표도 마찬가지
        self._current_search_match = None  # 페이지 구성이 바뀌면 검색 하이라이트 위치도 더 이상 유효하지 않음
        self.thumbnail_panel._build_generation += 1  # 진행 중이던 예약 배치가 있다면 무시하도록
        self.thumbnail_panel._clear_widgets()
        self._maybe_build_thumbnails()
        self.render_current_page()

    # ---------- 실행취소 / 재실행 ----------
    def _snapshot_before_edit(self):
        """페이지 구성을 바꾸는 편집(잘라내기/붙여넣기/순서 이동) 직전에 현재 상태를 저장해둔다."""
        if not self.doc:
            return
        try:
            data = self.doc.tobytes()
        except Exception:
            return
        self._undo_stack.append(data)
        # 개수 제한(30단계)만으로는 부족하다: 문서 한 개가 수십 MB인 경우(예: 스캔 PDF)
        # 30단계면 수백 MB~1GB까지 치솟을 수 있어서, 총 용량 기준으로도 함께 잘라낸다.
        # 오래된 기록부터 버리므로 최근 몇 단계는 항상 되돌릴 수 있다.
        while len(self._undo_stack) > self._undo_limit:
            self._undo_stack.pop(0)
        while len(self._undo_stack) > 1 and sum(len(d) for d in self._undo_stack) > self._undo_bytes_limit:
            self._undo_stack.pop(0)
        self._redo_stack.clear()  # 새로 편집을 하면 이전에 되돌렸던 미래(redo)는 의미가 없어짐
        self._sync_menu_actions_enabled()

    def _reload_doc_from_bytes(self, data: bytes):
        new_doc = fitz.open(stream=data, filetype="pdf")
        old_doc = self.doc
        self.doc = new_doc
        if old_doc:
            old_doc.close()
        self.selected_pages = set()
        self.current_page = max(0, min(self.current_page, len(self.doc) - 1))
        self._word_cache = {}
        self._link_cache = {}
        self._current_search_match = None

    def undo(self):
        if not self._undo_stack or not self.doc:
            return
        current_bytes = self.doc.tobytes()
        data = self._undo_stack.pop()
        self._redo_stack.append(current_bytes)
        self._reload_doc_from_bytes(data)
        self.mark_dirty()
        self.refresh_after_edit()
        self.status_label.setText("실행취소함")
        self._sync_menu_actions_enabled()

    def redo(self):
        if not self._redo_stack or not self.doc:
            return
        current_bytes = self.doc.tobytes()
        data = self._redo_stack.pop()
        self._undo_stack.append(current_bytes)
        self._reload_doc_from_bytes(data)
        self.mark_dirty()
        self.refresh_after_edit()
        self.status_label.setText("재실행함")
        self._sync_menu_actions_enabled()

    # ---------- 저장 ----------
    def mark_dirty(self):
        self._dirty = True
        self._update_window_title()
        self._sync_menu_actions_enabled()

    def _update_window_title(self):
        if not self.current_file_path:
            if self.doc is not None:
                prefix = "● " if self._dirty else ""
                self.setWindowTitle(f"{prefix}제목 없음 — {APP_TITLE}")
            else:
                self.setWindowTitle(APP_TITLE)
            return
        name = os.path.basename(self.current_file_path)
        prefix = "● " if self._dirty else ""
        self.setWindowTitle(f"{prefix}{name} — {APP_TITLE}")

    def _doc_still_encrypted(self) -> bool:
        """지금 메모리에 있는 문서가 아직 암호 정보를 지니고 있는지.
        (doc.needs_pass는 읽는 순간 인증이 풀리는 버그가 있어 쓰지 않고 metadata로 확인한다)"""
        try:
            return bool(self.doc and self.doc.metadata.get("encryption"))
        except Exception:
            return False

    def _encryption_save_args(self) -> dict:
        """저장할 때 원본의 암호 보호를 그대로 유지하기 위한 인자.
        보통은 PDF_ENCRYPT_KEEP 하나면 원본의 암호·권한이 그대로 보존된다(암호가 없던 파일은 그대로 평문).
        다만 실행취소/재실행을 거치면 메모리상의 문서에서 암호 정보가 사라지므로,
        그때는 열 때 입력받아 둔 암호로 다시 걸어준다."""
        if not self._doc_was_encrypted or self._doc_still_encrypted():
            return {"encryption": fitz.PDF_ENCRYPT_KEEP}
        if self._doc_password:
            return {"encryption": fitz.PDF_ENCRYPT_AES_256,
                    "user_pw": self._doc_password, "owner_pw": self._doc_password,
                    "permissions": self._doc_permissions if self._doc_permissions is not None else -1}
        return {"encryption": fitz.PDF_ENCRYPT_KEEP}

    def _warn_if_protection_lost(self) -> bool:
        """암호가 걸려 있던 파일인데 다시 걸 방법이 없는 경우(암호 없이 열리는 소유자 암호 전용 파일 등)
        저장하면 보호가 풀린다는 사실을 먼저 알린다. 계속해도 되면 True."""
        if not self._doc_was_encrypted or self._doc_still_encrypted() or self._doc_password:
            return True
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Warning)
        box.setWindowTitle("암호 보호 해제")
        box.setText("이 PDF는 암호로 보호된 파일이었습니다.\n"
                    "지금 저장하면 보호가 풀린 상태로 저장됩니다. 계속할까요?")
        go = box.addButton("계속 저장", QMessageBox.AcceptRole)
        box.addButton("취소", QMessageBox.RejectRole)
        box.setDefaultButton(go)
        box.exec_()
        return box.clickedButton() is go

    def save_pdf(self, path: str = None):
        if not self.doc:
            return
        target = path or self.current_file_path
        if not target:
            self.save_pdf_as()
            return
        if not self._warn_if_protection_lost():
            return
        tmp_path = target + ".mongtmp"
        try:
            # 원본과 같은 경로에 곧바로 저장하면 PyMuPDF가 "증분 저장이 아니면 안 된다"고
            # 막는 경우가 있어서, 임시 파일에 먼저 쓰고 나서 원래 경로로 바꿔치기한다.
            # (os.replace는 원자적이라, 쓰다가 실패해도 원본이 깨지지 않는다.)
            self.doc.save(tmp_path, deflate=True, **self._encryption_save_args())
            os.replace(tmp_path, target)
            self.current_file_path = target
            self._dirty = False
            self._update_window_title()
            self._sync_menu_actions_enabled()
            self.status_label.setText(f"저장 완료 ({os.path.basename(target)})")
            self.show_done_stamp("저장 완료")
        except Exception as e:
            # 실패했으면 쓰다 만 임시 파일이 원본 옆에 남지 않도록 치운다
            try:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)
            except OSError:
                pass
            QMessageBox.warning(self, "저장 실패", f"파일을 저장하지 못했습니다.\n{e}")

    def save_pdf_as(self):
        if not self.doc:
            return
        if self.current_file_path:
            default_name = os.path.basename(self.current_file_path)
        else:
            default_name = self._default_save_path or "untitled.pdf"
        path, _ = QFileDialog.getSaveFileName(self, "다른 이름으로 저장하기", default_name, "PDF Files (*.pdf)")
        if not path:
            return
        self.save_pdf(path)

    def _confirm_discard_changes(self) -> bool:
        """저장하지 않은 편집 내용이 있으면 저장/취소를 묻는다. 계속 진행해도 되면 True."""
        if not self.doc or not self._dirty:
            return True
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Question)
        box.setWindowTitle("저장하지 않은 변경사항")
        box.setText("저장하지 않은 편집 내용이 있습니다. 저장할까요?")
        # 표준 버튼(Save/Discard/Cancel)은 시스템 로캘에 따라 영어로 뜰 수 있어서,
        # 항상 한국어로 보이도록 직접 버튼을 만든다.
        save_btn = box.addButton("저장", QMessageBox.AcceptRole)
        box.addButton("저장 안 함", QMessageBox.DestructiveRole)  # 클릭 여부는 아래에서 "취소/저장이 아닌 경우"로 판정
        cancel_btn = box.addButton("취소", QMessageBox.RejectRole)  # Esc/창 닫기와도 자동으로 연결됨
        box.setDefaultButton(save_btn)
        box.exec_()
        clicked = box.clickedButton()
        if clicked is cancel_btn:
            return False
        if clicked is save_btn:
            self.save_pdf()
            return not self._dirty  # 저장이 실패했다면(경고창에서 확인만 누른 상태) 진행하지 않음
        return True  # 저장 안 함

    def close_document(self):
        """지금 열려 있는 문서를 닫고 '문서 없음' 상태로 되돌린다. (프로그램 종료가 아님)"""
        if not self.doc:
            return
        if not self._confirm_discard_changes():
            return
        self.doc.close()
        self.doc = None
        self.current_file_path = None
        self._dirty = False
        self._undo_stack = []
        self._redo_stack = []
        self._page_clipboard = None
        self._clipboard_mode = None
        self.selected_pages = set()
        self.current_page = 0
        self.bookmark_tree.clear()
        self.thumbnail_panel.rebuild()
        self.side_panel.hide()
        self.bookmark_toggle_btn.hide()
        self.set_nav_enabled(False)
        self.page_area.label.clear()
        self.page_area.label.resize(0, 0)
        self.status_label.setText("PDF를 열어주세요")
        self.setWindowTitle(APP_TITLE)
        self._update_empty_view()
        self._sync_menu_actions_enabled()

    # ---------- 상단 [메뉴] 드롭다운 ----------
    def _show_main_menu(self):
        self._sync_menu_actions_enabled()
        pos = self.menu_btn.mapToGlobal(self.menu_btn.rect().bottomLeft())
        self.main_menu.fade_enabled = False   # 왼쪽 위 [메뉴] 버튼: 페이드 없이 바로
        self.main_menu.exec_(pos)

    def _set_toggle_arrow(self, direction: str):
        """사이드 바 접기/펴기 버튼의 화살표 방향 ('left' = 접기, 'right' = 펴기)."""
        self._toggle_dir = direction
        self._update_arrow_icons()

    def _update_arrow_icons(self):
        """메뉴 버튼 ▾, 사이드 바 버튼 ‹ › 를 그림으로 (테마 색 따라 다시 그림)."""
        dpr = self.devicePixelRatioF() if hasattr(self, "devicePixelRatioF") else 1.0
        if hasattr(self, "menu_btn"):
            self.menu_btn.setIcon(arrow_icon("down", THEME["text"], 7, 5, dpr, pad_left=4))
        if hasattr(self, "bookmark_toggle_btn"):
            self.bookmark_toggle_btn.setIcon(
                arrow_icon(getattr(self, "_toggle_dir", "left"), THEME["panel"], 6, 10, dpr, chevron=True))

    def _update_search_icon(self):
        """검색란 앞 돋보기 그림 (테마 글자색, 고해상도 화면 대응)."""
        dpr = self.devicePixelRatioF() if hasattr(self, "devicePixelRatioF") else 1.0
        size = 15
        pm = QPixmap(int(size * dpr), int(size * dpr))
        pm.setDevicePixelRatio(dpr)
        pm.fill(Qt.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.Antialiasing)
        pen = QPen(QColor(THEME["dim"]))
        pen.setWidthF(1.8)
        pen.setCapStyle(Qt.RoundCap)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        p.drawEllipse(QRectF(1.5, 1.5, 8.5, 8.5))      # 렌즈
        p.drawLine(QPointF(9.0, 9.0), QPointF(13.2, 13.2))  # 손잡이
        p.end()
        self.search_icon.setPixmap(pm)

    def apply_theme_styles(self):
        """현재 테마(THEME)로 화면의 모든 위젯 스타일을 (다시) 입힌다. 테마를 바꿀 때마다 호출된다."""
        T = THEME
        if hasattr(self, "search_icon"):
            self._update_search_icon()
        self._update_arrow_icons()
        for b in (self.menu_btn, self.prev_btn, self.next_btn):
            b.setStyleSheet(qss_compact_btn())
        for e in (self.page_input, self.search_input):
            e.setStyleSheet(qss_line_edit())
        for b in (self.single_mode_btn, self.two_mode_btn, self.wide_mode_btn):
            b.setStyleSheet(qss_choice_btn("3px 12px"))
        for b in (self.bookmark_switch_btn, self.page_switch_btn):
            b.setStyleSheet(qss_choice_btn("4px 0px"))
        self.top_bar_widget.setStyleSheet(f"background-color: {T['panel']};")
        self.bookmark_toggle_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {_rgba(T['dim'], 150)}; color: {T['panel']}; border: none;
                border-top-right-radius: 7px; border-bottom-right-radius: 7px; font-weight: bold;
            }}
            QPushButton:hover {{ background-color: {_rgba(T['text'], 190)}; }}
        """)
        self.page_progress_bar.setStyleSheet(
            f"QScrollBar:vertical {{ background: {T['line']}; width: 10px; margin: 0px; }}"
            f"QScrollBar::handle:vertical {{ background: {T['dim']}; border-radius: 4px; min-height: 20px; }}"
            f"QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0px; border: none; }}"
            f"QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: transparent; }}"
        )
        self.page_area.apply_theme()
        self.bookmark_tree.apply_theme()
        self.thumbnail_panel.apply_theme()
        self._update_empty_view()
        if getattr(self, "doc", None) is not None:
            self.render_current_page()

    def change_theme(self, key: str):
        """메뉴에서 테마를 골랐을 때."""
        set_theme(key)
        apply_app_theme(QApplication.instance())
        self.settings.setValue("theme", THEME_KEY)
        self.apply_theme_styles()

    def change_animal(self, key: str):
        """테마 설정창에서 동물을 골랐을 때: 아이콘·빈 화면·위젯은 바로, 스플래시는 다음 실행부터."""
        if key not in ANIMAL_LABELS:
            return
        self.animal_key = key
        self.settings.setValue("animal", key)
        self._apply_animal_icon()
        self._update_empty_view()
        self.friend_widget.set_animal(key)
        self._refresh_friend_widget()
        self.main_menu.set_paw(key)

    def set_friend_widget(self, on: bool):
        self.friend_widget_on = bool(on)
        self.settings.setValue("friend_widget", self.friend_widget_on)
        self._refresh_friend_widget()

    def _work_dialog_open(self) -> bool:
        """HWP 변환·PDF 통합 같은 작업창이 화면 가운데에 떠 있는가."""
        return any(isinstance(w, WORK_DIALOGS) and w.isVisible()
                   for w in QApplication.topLevelWidgets())

    def _refresh_friend_widget(self):
        """위젯은 스위치가 켜져 있고, 문서가 열려 있거나 작업창이 떠 있을 때 보인다.
        (작업창이 뜨면 빈 화면 가운데 친구가 그 창에 가리므로 오른쪽 아래로 자리를 옮긴다)"""
        fw = getattr(self, "friend_widget", None)
        if fw is None:
            return
        fw.setVisible(self.friend_widget_on and fw.has_image()
                      and (self.doc is not None or self._work_dialog_open()))
        # 친구가 사라지는데 말풍선만 남아 허공을 가리키지 않도록 같이 거둔다
        ds = getattr(self, "done_stamp", None)
        if ds is not None and ds.isVisible() and not fw.isVisible():
            ds.hide()
        self._position_friend_widget()

    def _position_friend_widget(self):
        """창 오른쪽 아래 모서리에 바짝 붙여서 (오른쪽 끝 페이지 막대만 비켜서), 항상 다른 위젯들 위에.
        PetWidget은 그림 둘레에 여백(좌우 20px, 발 아래 14px)이 있으므로 그만큼 밖으로 내보낸다."""
        fw = getattr(self, "friend_widget", None)
        if fw is None or fw.isHidden():
            return
        bar = self.page_progress_bar.width() if self.page_progress_bar.isVisible() else 0
        fw.move(self.width() - fw.width() + 20 - bar - 4, self.height() - fw.height() + 14 - 4)
        fw.raise_()

    def _open_menu_from_friend(self, fw, beside: bool = False):
        """친구를 누르면 메뉴를 띄운다.
        오른쪽 아래 위젯: 위젯 바로 위(오른쪽 맞춤) / 빈 화면 가운데 친구: 그림 오른쪽 옆(세로 가운데 맞춤).
        (PetWidget은 그림 좌우에 20px 여백이 있으므로 그만큼 빼고 20px 띄운다)"""
        self._sync_menu_actions_enabled()
        hint = self.main_menu.sizeHint()
        if beside:
            pos = fw.mapToGlobal(QPoint(fw.width() - 20 + 20, (fw.height() - hint.height()) // 2))  # 그림 오른쪽 끝에서 20px
        else:
            pos = fw.mapToGlobal(QPoint(fw.width() - hint.width() - 10, 4 - hint.height()))
        self.main_menu.fade_enabled = True    # 친구(빈 화면 가운데·오른쪽 아래 위젯): 페이드인/아웃
        self.main_menu.popup(pos)

    def show_done_stamp(self, text: str):
        """작업이 끝났음을 알리는 말풍선. 위젯(또는 빈 화면 가운데 친구) 옆에만 나오고, 친구가 안 보이면 생략.
        (별도 대화상자에서 작업이 끝나도 늘 메인창의 친구 옆에 나온다)"""
        fw = self.friend_widget
        if not fw.isHidden():
            # 말풍선 꼬리 끝 = 친구 머리 왼쪽 위, 그림과 늘 같은 간격 (동물마다 따로 계산)
            anchor = fw.mapTo(self, fw.bubble_anchor())
        elif self.doc is None and not self.empty_view.isHidden():
            anchor = self.empty_pic.mapTo(self, self.empty_pic.bubble_anchor())   # 빈 화면 가운데 친구
        else:
            return   # 말할 친구가 안 보이면(위젯 꺼짐) 말풍선 없이 상태 표시줄 안내만
        self.done_stamp.stamp(text, self.animal_key, anchor)

    def maybe_first_run_theme(self):
        """처음 실행했을 때만 테마 설정창(Friends / Color Theme)을 먼저 보여준다."""
        if self.settings.value("theme_intro_done", False, type=bool):
            return
        self.settings.setValue("theme_intro_done", True)
        self.open_theme_dialog()

    def _apply_animal_icon(self):
        icon = animal_icon(self.animal_key)
        if not icon.isNull():
            self.setWindowIcon(icon)
            QApplication.instance().setWindowIcon(icon)

    def open_theme_dialog(self):
        ThemeDialog(self).exec_()

    def _update_empty_view(self):
        """문서를 열기 전 빈 화면: 페이지 영역 가운데에 동물 그림."""
        lbl = getattr(self, "empty_view", None)
        if lbl is None:
            return
        self._refresh_friend_widget()
        if self.doc is not None or self._work_dialog_open():
            lbl.hide()
            return
        if self.empty_pic.property("animal") != self.animal_key:
            self.empty_pic.set_animal(self.animal_key)
            self.empty_pic.setProperty("animal", self.animal_key)
        self.empty_pic.setVisible(self.empty_pic.has_image())
        lbl.adjustSize()
        lbl.move(max(0, (self.page_container.width() - lbl.width()) // 2),
                 max(0, (self.page_container.height() - lbl.height()) // 2 - 20))
        lbl.show()
        lbl.raise_()

    def _sync_menu_actions_enabled(self):
        has_doc = self.doc is not None
        self.save_action.setEnabled(has_doc and self._dirty)
        self.save_as_action.setEnabled(has_doc)
        self.undo_action.setEnabled(bool(self._undo_stack))
        self.redo_action.setEnabled(bool(self._redo_stack))
        self.print_action.setEnabled(has_doc)
        self.export_image_action.setEnabled(has_doc)
        self.compress_action.setEnabled(has_doc)
        self.page_number_action.setEnabled(has_doc)
        self.close_doc_action.setEnabled(has_doc)

    # ---------- 렌더링 ----------
    def _add_page_border(self, img: QImage) -> QImage:
        """화면에 표시되는 페이지 이미지 가장자리에 옅은 테두리선을 그린다(인쇄물에는 영향 없음)."""
        painter = QPainter(img)
        painter.setPen(QPen(QColor(THEME["page_border"]), 1))
        painter.setBrush(Qt.NoBrush)
        painter.drawRect(0, 0, img.width() - 1, img.height() - 1)
        painter.end()
        return img

    def _composite_row(self, slots, vw, vh, margin, gap, left_align, seams=None,
                        segment_starts=None, counts_per_segment=None):
        """slots: [(page_idx_or_None, QImage_or_None, w, h), ...] 를 한 줄로 이어 그린 합성 이미지와
        클릭 판정 영역 목록을 반환. page_idx가 None인 슬롯은 빈 칸(Two 모드의 1쪽 왼쪽 공백)으로,
        이미지도 클릭 영역도 만들지 않는다.

        segment_starts/counts_per_segment가 함께 주어지면(Wide 모드), slots를 모니터 구간
        개수만큼 순서대로 나눠서 각 구간의 시작 위치부터 새로 배치한다 — 한 구간에 남는
        공간이 있어도 거기서 끝내고 다음 구간으로 안 넘겨서, 모니터마다 정해진 자기 몫만큼만
        채워지게 한다(구간 하나가 사이드바 등으로 좁아져도 다른 구간에는 영향이 없음).

        segment 정보 없이 seams만 주어지면(기존 방식), 어떤 페이지가 모니터 경계에 걸쳐
        잘려 보일 것 같으면 그 페이지를 통째로 다음 모니터 시작 위치로 밀어서 배치한다."""
        avail_w = max(vw - margin * 2, 10)

        composite = QImage(vw, vh, QImage.Format_RGB888)
        composite.fill(QColor(THEME["bg2"]))
        painter = QPainter(composite)
        painter.setRenderHint(QPainter.Antialiasing)

        regions = []
        drawn = []  # (page_idx, im, w, h, x) — 실제로 그려진 것만

        if segment_starts is not None and counts_per_segment is not None:
            slot_iter = iter(slots)
            for seg_start, seg_count in zip(segment_starts, counts_per_segment):
                x = seg_start
                for _ in range(seg_count):
                    try:
                        page_idx, im, w, h = next(slot_iter)
                    except StopIteration:
                        break
                    if im is not None:
                        painter.drawImage(x, margin, im)
                        regions.append((page_idx, x, w))
                    drawn.append((page_idx, im, w, h, x))
                    x += w + gap
        else:
            total_content_w = sum(w for _, _, w, _ in slots) + gap * (len(slots) - 1) if slots else 0
            if left_align:
                start_x = margin
            else:
                start_x = margin + max(0, (avail_w - total_content_w) // 2)
            x = start_x
            for page_idx, im, w, h in slots:
                if seams:
                    for seam in seams:
                        if x < seam < x + w:
                            x = seam  # 경계에 걸치지 않도록 다음 모니터 시작 위치로 통째로 밀기
                            break
                if x + w > vw - margin:
                    break  # 남은 공간에 안 들어가면 이후 페이지는 그리지 않음
                if im is not None:
                    painter.drawImage(x, margin, im)
                    regions.append((page_idx, x, w))
                drawn.append((page_idx, im, w, h, x))
                x += w + gap

        # 선택된 페이지들: 두툼한 파란색 둥근 테두리 — 아직 클릭으로 선택한 적 없으면 아무 것도 안 그림
        border_width = 6
        border_radius = 10
        accent = QColor(THEME["sel"])  # 로고와 같은 계열의 파란색
        for page_idx, im, w, h, sx in drawn:
            if page_idx is not None and page_idx in self.selected_pages:
                pen = QPen(accent, border_width)
                pen.setJoinStyle(Qt.RoundJoin)
                painter.setPen(pen)
                painter.setBrush(Qt.NoBrush)
                rect = QRectF(
                    sx - border_width / 2 - 1,
                    margin - border_width / 2 - 1,
                    w + border_width + 2,
                    h + border_width + 2,
                )
                painter.drawRoundedRect(rect, border_radius, border_radius)

        painter.end()
        return composite, regions

    def show_about(self):
        dlg = QDialog(self)
        dlg.setWindowTitle("프로그램 정보")
        lay = QVBoxLayout(dlg)
        lay.setContentsMargins(28, 22, 28, 18)
        lay.setSpacing(10)
        pet = PetWidget(160, hop=False)
        pet.set_animal(self.animal_key)
        if pet.has_image():
            lay.addWidget(pet, 0, Qt.AlignHCenter)
        title = QLabel(f"<b style='font-size:15px'>{APP_TITLE}</b><br>버전 {APP_VERSION}")
        title.setAlignment(Qt.AlignCenter)
        lay.addWidget(title)
        desc = QLabel("PDF 뷰어/페이지 편집기 (AGPL-3.0) by Min")
        desc.setAlignment(Qt.AlignCenter)
        f = desc.font()                       # 기본 글자보다 한 단계 작게
        if f.pointSizeF() > 0:
            f.setPointSizeF(f.pointSizeF() - 1)
        else:
            f.setPixelSize(max(8, f.pixelSize() - 1))
        desc.setFont(f)
        desc.setStyleSheet(f"color: {THEME['dim']};")
        lay.addWidget(desc)
        btns = QDialogButtonBox(QDialogButtonBox.Ok)
        btns.button(QDialogButtonBox.Ok).setText("확인")
        btns.accepted.connect(dlg.accept)
        btns.setCenterButtons(True)
        lay.addWidget(btns)
        dlg.exec_()

    def render_current_page(self):
        if not self.doc:
            return

        viewport_size = self.page_area.viewport().size()
        vw, vh = viewport_size.width(), viewport_size.height()
        if vw <= 0 or vh <= 0:
            return

        self._page_regions = []
        text_words_px = None  # Single 모드 + 페이지 맞춤 상태에서만 채워짐 (그 외엔 텍스트 선택 비활성)
        region_map = None     # (page_idx, scale) — 영역 가리기는 단일 보기에서만 (좌표가 1:1이라 안전)
        target_page = self.doc[self.current_page]
        page_w_pt, page_h_pt = target_page.rect.width, target_page.rect.height
        if page_w_pt <= 0 or page_h_pt <= 0:
            return

        if self.zoom > MIN_ZOOM:
            # 확대 상태: 선택된(현재) 페이지 한 장만, 폭/높이 둘 다 맞춰서 렌더링
            fit_scale = min(vw / page_w_pt, vh / page_h_pt)
            final_scale = max(fit_scale, 0.01) * self.zoom
            pix = target_page.get_pixmap(matrix=fitz.Matrix(final_scale, final_scale))
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
            img = self._add_page_border(img)
            # 확대 상태에서도 글자 위 드래그=텍스트 선택(여백 드래그=화면 이동). 이미지가 QLabel에
            # 1:1로 놓이므로 PDF 좌표에 final_scale만 곱하면 된다.
            text_words_px = [
                (QRectF(x0 * final_scale, y0 * final_scale, (x1 - x0) * final_scale, (y1 - y0) * final_scale),
                 text, self.current_page, block_no, line_no)
                for (x0, y0, x1, y1, text, block_no, line_no) in self._get_page_words(self.current_page)
            ]
            # 영역 가리기용: 화면 픽셀 -> PDF 좌표로 되돌릴 기준 (단일 보기에서만 쓴다)
            region_map = (self.current_page, final_scale)
        else:
            margin = 9
            avail_h = max(vh - margin * 2, 10)
            avail_w = max(vw - margin * 2, 10)
            gap = 10

            if self.view_mode == "single":
                # 항상 정확히 한 장만, 폭/높이 모두 맞춤
                self._row_anchor = self.current_page
                fit_scale = min(vw / page_w_pt, vh / page_h_pt)
                pix = target_page.get_pixmap(matrix=fitz.Matrix(fit_scale, fit_scale))
                img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
                img = self._add_page_border(img)
                self._page_regions = [(self.current_page, 0, img.width())]

                # 텍스트 드래그 선택: 이 상태(확대 안 한 Single 모드)에서는 페이지 이미지와
                # QLabel 좌표가 1:1로 정확히 대응하기 때문에, PDF 단어 좌표에 fit_scale만
                # 곱하면 바로 화면 픽셀 좌표가 된다.
                text_words_px = [
                    (QRectF(x0 * fit_scale, y0 * fit_scale, (x1 - x0) * fit_scale, (y1 - y0) * fit_scale),
                     text, self.current_page, block_no, line_no)
                    for (x0, y0, x1, y1, text, block_no, line_no) in self._get_page_words(self.current_page)
                ]
                region_map = (self.current_page, fit_scale)

            elif self.view_mode == "two":
                # 두 쪽 스프레드: 1쪽은 혼자 오른쪽에(왼쪽은 빈 칸), 이후 (2,3)(4,5)... 순으로
                # 짝-홀 페이지가 묶여 홀수 쪽이 항상 오른쪽에 오도록 한다(일반적인 책 펼침 방식).
                # 단, 문서가 아주 짧으면(1~2쪽) 이 '표지 공백' 컨셉을 다르게 적용한다:
                # 1쪽뿐이면 중앙 정렬은 유지하되 왼쪽 자리에, 2쪽이면 공백 없이 나란히.
                if len(self.doc) == 1:
                    spread_start = 0
                    self._row_anchor = 0
                    real_indices = [0]
                    blank_side = "right"  # 페이지는 왼쪽 자리, 오른쪽은 비워서 중앙 정렬감 유지
                elif len(self.doc) == 2:
                    spread_start = 0
                    self._row_anchor = 0
                    real_indices = [0, 1]
                    blank_side = None
                else:
                    spread_start = self._two_mode_spread_start(self._row_anchor)
                    self._row_anchor = spread_start
                    if spread_start == 0:
                        real_indices = [0]
                        blank_side = "left"
                    elif spread_start + 1 < len(self.doc):
                        real_indices = [spread_start, spread_start + 1]
                        blank_side = None
                    else:
                        real_indices = [spread_start]  # 마지막 쪽이 짝을 못 찾는 경우
                        blank_side = "right"  # 왼쪽 자리에 표시, 오른쪽은 공백

                if self.current_page not in real_indices:
                    self.current_page = spread_start

                # Wide 모드와 같은 규칙: 기준(1쪽) 크기로 '한 칸의 크기'를 정하고, 가로형처럼 기준과 다른
                # 쪽은 그 칸 폭(=세로 쪽 폭)에 딱 맞춰 줄여서 넣는다. 가로·세로가 섞여도 두 쪽의 폭이
                # 늘 같아 들쭉날쭉하지 않고, 칸 밖으로 밀려 잘리는 쪽도 없다.
                ref_page = self.doc[0]
                rw_pt, rh_pt = ref_page.rect.width, ref_page.rect.height
                slot_count = len(real_indices) + (1 if blank_side else 0)
                max_scale_by_height = avail_h / max(rh_pt, 0.01)
                total_gap = gap * (slot_count - 1)
                rounding_slack = slot_count * 2
                scale_by_width = (avail_w - total_gap - rounding_slack) / max(slot_count * rw_pt, 0.01)
                scale = max(min(max_scale_by_height, scale_by_width), 0.01)
                slot_w = rw_pt * scale  # 한 칸의 폭(px)

                blank_slot = (None, None, int(slot_w), int(rh_pt * scale))
                slots = []  # (page_idx_or_None, QImage_or_None, w, h)
                if blank_side == "left":
                    slots.append(blank_slot)
                for idx in real_indices:
                    p = self.doc[idx]
                    p_pw_pt, p_ph_pt = p.rect.width, p.rect.height
                    page_scale = scale
                    if p_ph_pt * page_scale > avail_h:
                        page_scale = avail_h / p_ph_pt
                    if p_pw_pt * page_scale > slot_w:
                        page_scale = min(page_scale, slot_w / p_pw_pt)
                    pix = p.get_pixmap(matrix=fitz.Matrix(page_scale, page_scale))
                    pimg = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
                    pimg = self._add_page_border(pimg)
                    slots.append((idx, pimg, pimg.width(), pimg.height()))
                if blank_side == "right":
                    slots.append(blank_slot)

                img, self._page_regions = self._composite_row(
                    slots, vw, vh, margin, gap, left_align=False
                )

                # 텍스트 드래그 선택: Two 모드는 페이지가 나란히 두 장(또는 한 장) 놓이는 것뿐이라,
                # 각 페이지가 실제로 그려진 x 시작점(_page_regions)과 y 시작점(margin, 모든 페이지가
                # 같은 줄에 놓이므로 공통)만 알면 Single 모드와 똑같은 방식으로 좌표를 옮길 수 있다.
                text_words_px = []
                for page_idx, x_start, _width in self._page_regions:
                    for (x0, y0, x1, y1, text, block_no, line_no) in self._get_page_words(page_idx):
                        text_words_px.append((
                            QRectF(x_start + x0 * scale, margin + y0 * scale, (x1 - x0) * scale, (y1 - y0) * scale),
                            text, page_idx, block_no, line_no
                        ))

            else:  # "wide"
                # 한 줄에 몇 장을 보여줄지, 그리고 페이지를 얼마나 크게 그릴지는 모두
                # 창 크기만으로 정해지는 '고정값' — 매 묶음마다 다시 계산하지 않는다.
                # 이래야 문서 끝(페이지가 몇 장 안 남은 마지막 묶음)까지 갔다가 되돌아와도
                # 그 전/다음 묶음들의 경계와 페이지 크기가 흔들리지 않는다.
                pages_per_row = self._wide_pages_per_row()
                max_pages_available = min(len(self.doc) - self._row_anchor, pages_per_row)
                scale = self._wide_page_scale()

                # 모니터 구간마다 몇 장씩 배정할지 먼저 정한다 — 한 구간에 남는 공간이
                # 있어도 다음 구간으로 넘기지 않아서, 사이드바로 좁아진 구간은 그만큼만
                # 적게, 온전한 구간은 항상 3장이 나온다.
                page_disp_w = self.doc[0].rect.width * scale
                segments = self._wide_segments()
                seg_counts = []
                remaining = max_pages_available
                for _, width in segments:
                    n_seg = min(self._wide_seg_page_count(width, page_disp_w, gap), remaining)
                    n_seg = max(n_seg, 0)
                    seg_counts.append(n_seg)
                    remaining -= n_seg

                shown = []  # (page_idx, QImage, disp_w)
                idx = self._row_anchor
                for count in seg_counts:
                    for _ in range(count):
                        if idx >= len(self.doc):
                            break
                        p = self.doc[idx]
                        p_pw_pt, p_ph_pt = p.rect.width, p.rect.height
                        if p_pw_pt <= 0 or p_ph_pt <= 0:
                            break
                        # 기준(1쪽)과 페이지 크기가 다른 문서(예: 페이지마다 용지 크기가
                        # 섞여 있는 PDF)에서는, 전체에 적용하는 고정 배율(scale) 그대로
                        # 그리면 이 페이지만 자기 칸 폭이나 세로 가용 공간을 넘어서 잘려
                        # 보일 수 있다. 그런 페이지만 배율을 한 번 더 줄여서 절대 잘리지
                        # 않게 안전장치를 둔다(3항 원칙: 잘리느니 차라리 더 작게).
                        page_scale = scale
                        if p_ph_pt * page_scale > avail_h:
                            page_scale = avail_h / p_ph_pt
                        if p_pw_pt * page_scale > page_disp_w:
                            page_scale = min(page_scale, page_disp_w / p_pw_pt)
                        pix = p.get_pixmap(matrix=fitz.Matrix(page_scale, page_scale))
                        pimg = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
                        pimg = self._add_page_border(pimg)
                        shown.append((idx, pimg, pimg.width()))
                        idx += 1

                shown_ids = [i for i, _, _ in shown]
                if self.current_page not in shown_ids:
                    # 선택된 페이지가 화면에서 벗어났으면(리사이즈 등) 줄의 시작 페이지로 선택을 되돌림
                    self.current_page = self._row_anchor

                slots = [(idx, im, w, im.height()) for idx, im, w in shown]
                segment_starts = [s for s, _ in segments]
                img, self._page_regions = self._composite_row(
                    slots, vw, vh, margin, gap, left_align=True,
                    segment_starts=segment_starts, counts_per_segment=seg_counts,
                )

        if img is None:
            return

        # ---- 링크 영역 + 검색 하이라이트 좌표 계산 ----
        # 이미 계산해둔 _page_regions(페이지별 x 오프셋 + 화면에 표시된 폭)에서 "그 페이지에 실제로
        # 쓰인 배율"을 역산(표시폭 ÷ 원래 페이지 폭)하면, Single/Two/Wide 어느 모드든, 심지어 Wide
        # 모드에서 페이지마다 배율이 살짝 다르게 안전보정된 경우까지 전부 같은 방식으로 처리할 수 있다.
        # 세로 시작 위치(y 오프셋)만 모드에 따라 다르다: 확대 상태이거나 Single 모드면 페이지 이미지가
        # 캔버스 전체를 차지해 0, Two/Wide는 _composite_row가 위쪽에 margin(9)만큼 여백을 두고 그린다.
        y_off = 0 if (self.zoom > MIN_ZOOM or self.view_mode == "single") else 9
        self._link_regions_px = []
        search_highlight_px = None
        for page_idx, x_off, disp_w in self._page_regions:
            page_rect_w = self.doc[page_idx].rect.width
            if page_rect_w <= 0:
                continue
            s = disp_w / page_rect_w
            for (lx0, ly0, lx1, ly1), kind, target in self._get_page_links(page_idx):
                self._link_regions_px.append((
                    QRectF(x_off + lx0 * s, y_off + ly0 * s, (lx1 - lx0) * s, (ly1 - ly0) * s),
                    kind, target, page_idx,
                ))
            if self._current_search_match is not None and self._current_search_match[0] == page_idx:
                r = self._current_search_match[1]
                search_highlight_px = QRectF(
                    x_off + r.x0 * s, y_off + r.y0 * s, (r.x1 - r.x0) * s, (r.y1 - r.y0) * s
                )

        # 가리기/지우기/바꾸기는 화면 픽셀이 아니라 PDF 좌표로 해야 한다.
        # text_words_px는 페이지마다 _get_page_words 순서를 그대로 따르므로, 페이지별로 차례대로
        # 짝지으면 같은 순서의 PDF 좌표 목록이 만들어진다(_get_page_words는 캐시되어 비용이 없다).
        text_words_pdf = []
        if text_words_px:
            cursor = {}
            for _r, _t, page_idx, _b, _l in text_words_px:
                words = self._get_page_words(page_idx)
                i = cursor.get(page_idx, 0)
                cursor[page_idx] = i + 1
                text_words_pdf.append((page_idx, tuple(words[i][:4])) if i < len(words) else (page_idx, None))
        self.page_area.label.set_selectable_words(text_words_px or [], text_words_pdf)
        self.page_area.label.set_region_map(region_map)
        if self.region_mode and region_map is None:   # 두 쪽·와이드로 바뀌면 영역 모드를 푼다
            self.set_region_mode(False, quiet=True)
        self.page_area.label.set_link_regions(self._link_regions_px)
        self.page_area.label.set_search_highlight(search_highlight_px)
        self.page_area.set_image(img)

        zoom_pct = round(self.zoom * 100)
        if self.view_mode in ("two", "wide") and not self.selected_pages:
            self.status_label.setText(
                f"{self.current_page + 1} / {len(self.doc)}쪽 · {zoom_pct}% — 페이지를 클릭하면 선택되어 인쇄할 수 있습니다"
            )
        elif len(self.selected_pages) > 1:
            self.status_label.setText(
                f"{len(self.selected_pages)}쪽 선택됨 · {zoom_pct}% — Enter를 누르면 선택된 페이지가 모두 인쇄됩니다"
            )
        else:
            display_page = next(iter(self.selected_pages)) if self.selected_pages else self.current_page
            self.status_label.setText(
                f"{display_page + 1} / {len(self.doc)}쪽 · {zoom_pct}% — Enter를 누르면 현재 페이지가 인쇄됩니다"
            )
        self._sync_progress_bar()

    def _sync_progress_bar(self):
        """오른쪽 진행 표시줄을 현재 문서/쪽 상태와 맞춘다 (프로그램에 의한 갱신이라 신호는 잠시 막음)."""
        self.page_progress_bar.blockSignals(True)
        if not self.doc or len(self.doc) <= 1:
            self.page_progress_bar.setRange(0, 0)
            self.page_progress_bar.setEnabled(False)
        else:
            self.page_progress_bar.setRange(1, len(self.doc))
            self.page_progress_bar.setPageStep(1)
            self.page_progress_bar.setValue(self.current_page + 1)
            self.page_progress_bar.setEnabled(True)
        self.page_progress_bar.blockSignals(False)

    def on_progress_bar_changed(self, value: int):
        # 사용자가 오른쪽 진행 표시줄을 드래그/클릭했을 때 — 해당 쪽으로 바로 이동
        self._navigate_to(value - 1)

    def on_page_click(self, x: int, y: int, ctrl_held: bool = False):
        # 링크 영역이 최우선 — 어느 모드에서든 링크를 클릭했으면 그걸 먼저 처리하고,
        # 페이지 선택 등 나머지 클릭 동작은 하지 않는다.
        if self._handle_link_click(x, y):
            return
        # Two/Wide 모드에서 클릭한 위치가 어느 페이지인지 찾아 선택한다.
        # - 일반 클릭: 그 페이지만 단독 선택(이미 그 페이지 하나만 선택되어 있었다면 해제/토글)
        # - Ctrl+클릭(Wide 모드에서만): 기존 선택은 유지한 채 그 페이지를 추가/제외(다중 선택)
        # Single 모드는 선택 개념이 없어서 클릭이 아무 동작도 하지 않는다.
        self._kb_target = "doc"
        if self.view_mode == "single":
            return
        for page_idx, x_start, width in self._page_regions:
            if x_start <= x <= x_start + width:
                if ctrl_held and self.view_mode == "wide":
                    if page_idx in self.selected_pages:
                        self.selected_pages.discard(page_idx)
                    else:
                        self.selected_pages.add(page_idx)
                else:
                    if self.selected_pages == {page_idx}:
                        self.selected_pages = set()  # 단독 선택된 페이지를 다시 클릭 -> 전체 해제
                    else:
                        self.selected_pages = {page_idx}
                        self.current_page = page_idx
                self.render_current_page()
                if page_idx in self.selected_pages:
                    self._center_thumb(page_idx)
                elif hasattr(self, "thumbnail_panel"):
                    self.thumbnail_panel.sync_selection()
                return

    def _page_step(self) -> int:
        """이전/다음(또는 휠 스크롤) 한 번에 몇 쪽씩 넘길지.
        Wide 모드는 항상 고정 장수(_wide_pages_per_row)만큼 넘겨야 묶음 경계가 안 흔들리고,
        그 외(Two 등)는 방금 실제로 화면에 그려진 장수를 기준으로 한다."""
        if self.view_mode == "wide":
            return self._wide_pages_per_row()
        return len(self._page_regions) if len(self._page_regions) > 1 else 1

    def prev_page(self):
        self.jump_by(-self._page_step())

    def next_page(self):
        self.jump_by(self._page_step())

    def _center_thumb(self, page_index: int):
        """문서 뷰에서 선택한 페이지를 페이지뷰에서도 가운데로 보여준다 (선택 테두리 동기화 포함)."""
        if hasattr(self, "thumbnail_panel"):
            self.thumbnail_panel.sync_selection()
            self.thumbnail_panel.center_on_page(page_index)

    def _thumb_keys_active(self) -> bool:
        """방향키가 '페이지뷰 중심' 동작을 따를지. 마지막으로 페이지뷰 썸네일을 클릭했고, 사이드 바가
        실제로 펼쳐져 있으며(폭 > 0) 그 안에 [페이지] 탭이 보일 때만 True.
        (사이드 바를 접어도 위젯 자체는 '보이는' 상태로 남기 때문에 폭으로 판단해야 한다)"""
        return (self._kb_target == "thumb"
                and self.side_panel.isVisible()
                and self.splitter.sizes()[0] > 0
                and self.side_stack.currentWidget() is self.thumbnail_panel)

    def _arrow_page_flip(self, direction: int) -> bool:
        """↑/↓: PageUp/PageDown과 같은 쪽 넘기기. Single 모드에서 확대돼 화면이 스크롤되는 상태라면
        ↑/↓는 원래대로 화면 스크롤에 쓰이도록 False를 돌려준다."""
        if self.view_mode == "single":
            label = self.page_area.label
            if hasattr(label, "is_scrollable") and label.is_scrollable():
                return False
            self.prev_page() if direction < 0 else self.next_page()
            return True
        had_single = len(self.selected_pages) == 1
        idxs = [p for p, _, _ in self._page_regions]
        if not idxs:
            return True
        target = (idxs[-1] + 1) if direction > 0 else (idxs[0] - 1)
        if not (0 <= target < len(self.doc)):
            return True  # 문서의 처음/끝
        if had_single:
            self._sync_document_view_to(target)  # 선택은 유지한 채 묶음만 이동
            shown = [p for p, _, _ in self._page_regions]
            self.selected_pages = {shown[0]}
            self.current_page = shown[0]
            self.render_current_page()
            self._center_thumb(shown[0])
        else:
            self.prev_page() if direction < 0 else self.next_page()
        return True

    def _arrow_select(self, key) -> bool:
        """한 장이 선택된 상태에서 방향키로 선택 페이지를 옮긴다 (마우스 없이 선택 인쇄를 빠르게 하려는 용도).
        - 마지막으로 페이지뷰(썸네일)를 클릭했으면: 페이지뷰 안에서 상하좌우로 이동, 화면 밖이면 스크롤
        - 아니면 Two/Wide 문서 뷰에서 좌/우로 이동. 보이는 쪽의 끝에서 한 번 더 누르면 다음(이전) 묶음으로
          넘어가며 다음은 가장 왼쪽, 이전은 가장 오른쪽 페이지가 선택된다.
        - ↑/↓는 문서 뷰에서 PageUp/PageDown처럼 이전/다음 쪽(묶음)으로 넘긴다. 한 장 선택 상태였다면
          넘어간 묶음의 가장 왼쪽 페이지를 선택해서 ←/→ 선택 이동을 바로 이어갈 수 있게 한다.
        처리했으면 True."""
        if not self.doc:
            return False
        if key not in (Qt.Key_Left, Qt.Key_Right, Qt.Key_Up, Qt.Key_Down):
            return False
        thumb_active = self._thumb_keys_active()
        if thumb_active:
            if len(self.selected_pages) != 1:
                return False  # 페이지뷰에서 여러 장 선택 중이면 방향키는 패널 스크롤 등 본래 동작
            d_row = {Qt.Key_Up: -1, Qt.Key_Down: 1}.get(key, 0)
            d_col = {Qt.Key_Left: -1, Qt.Key_Right: 1}.get(key, 0)
            return self.thumbnail_panel.move_selection(d_row, d_col)
        # ---- 문서 뷰 ----
        if key in (Qt.Key_Up, Qt.Key_Down):
            return self._arrow_page_flip(-1 if key == Qt.Key_Up else 1)
        step = -1 if key == Qt.Key_Left else 1
        if self.view_mode == "single":
            # Single: ←/→ = 이전/다음 쪽 (확대돼 가로 스크롤 중이면 화면 스크롤)
            return self._arrow_page_flip(step)
        sel = next(iter(self.selected_pages)) if len(self.selected_pages) == 1 else None
        idxs = [p for p, _, _ in self._page_regions]
        if sel is None or sel not in idxs:
            # Two/Wide에서 한 장 선택이 아니면 ←/→는 그냥 이전/다음 쪽 넘기기
            self.prev_page() if step < 0 else self.next_page()
            return True
        pos = idxs.index(sel) + step
        if 0 <= pos < len(idxs):
            new = idxs[pos]
            self.selected_pages = {new}
            self.current_page = new
            self.render_current_page()
        else:
            target = (idxs[-1] + 1) if step > 0 else (idxs[0] - 1)
            if not (0 <= target < len(self.doc)):
                return True  # 문서의 처음/끝 — 더 갈 곳 없음
            self._sync_document_view_to(target)
            shown = [p for p, _, _ in self._page_regions]
            new = shown[0] if step > 0 else shown[-1]
            if new == sel:
                new = target  # 묶음 경계가 어긋나 같은 쪽이 다시 맨 왼쪽/오른쪽이면, 실제로 한 칸 이동시킨다
            self.selected_pages = {new}
            self.current_page = new
            self.render_current_page()
        self._center_thumb(new)
        return True

    def eventFilter(self, obj, event):
        # 작업창(HWP 변환·PDF 통합 등)이 뜨거나 닫히면 친구 자리를 다시 잡는다.
        # 창이 완전히 뜬 뒤/닫힌 뒤에 판단해야 하므로 한 박자 뒤로 미룬다.
        if event.type() in (QEvent.Show, QEvent.Hide, QEvent.Close) and isinstance(obj, WORK_DIALOGS):
            QTimer.singleShot(0, self._update_empty_view)
        # 페이지 영역 크기가 바뀌면(문서를 닫으며 사이드 바가 접히는 등) 빈 화면 친구를 다시 가운데로
        if (event.type() == QEvent.Resize and obj is getattr(self, "page_container", None)
                and self.doc is None):
            QTimer.singleShot(0, self._update_empty_view)
        # Tab: 사이드 바(북마크/페이지뷰) 펼치기/접기. Qt는 Tab을 '다음 위젯으로 포커스 이동'에
        # 먼저 써버려서 QShortcut으로는 안정적으로 안 잡히므로 여기서 가로챈다.
        # 입력칸(쪽 번호·검색 등)에 커서가 있을 때는 Tab 본래 동작(다음 칸 이동)을 그대로 둔다.
        if (event.type() == QEvent.KeyPress and event.key() == Qt.Key_Tab
                and not (event.modifiers() & (Qt.ControlModifier | Qt.AltModifier | Qt.ShiftModifier))
                and isinstance(obj, QWidget) and obj.window() is self
                and not isinstance(QApplication.focusWidget(), (QLineEdit, QAbstractSpinBox, QComboBox,
                                                                QTextEdit, QPlainTextEdit))):
            if self.doc and self.bookmark_toggle_btn.isVisible():
                self.toggle_bookmark_panel()
            return True
        if (event.type() == QEvent.KeyPress
                and event.key() in (Qt.Key_Left, Qt.Key_Right, Qt.Key_Up, Qt.Key_Down)
                and not (event.modifiers() & (Qt.ControlModifier | Qt.AltModifier | Qt.ShiftModifier))
                and isinstance(obj, QWidget) and obj.window() is self):
            focus = QApplication.focusWidget()
            # 입력칸·목록(북마크 트리 등)에서는 방향키 본래 동작을 그대로 둔다
            if not isinstance(focus, (QLineEdit, QAbstractSpinBox, QComboBox, QTextEdit,
                                      QPlainTextEdit, QAbstractItemView)):
                if self._arrow_select(event.key()):
                    return True
        return super().eventFilter(obj, event)

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key_Left, Qt.Key_Right, Qt.Key_Up, Qt.Key_Down) \
                and not (event.modifiers() & (Qt.ControlModifier | Qt.AltModifier | Qt.ShiftModifier)) \
                and self._arrow_select(event.key()):
            event.accept()
            return
        if event.key() in (Qt.Key_Left, Qt.Key_PageUp):
            self.prev_page()
        elif event.key() in (Qt.Key_Right, Qt.Key_PageDown):
            self.next_page()
        elif event.key() == Qt.Key_Home:
            self._navigate_to(0)
        elif event.key() == Qt.Key_End:
            if self.doc:
                self._navigate_to(len(self.doc) - 1)
        elif event.key() in (Qt.Key_Return, Qt.Key_Enter):
            self.print_current_page()
        elif event.key() == Qt.Key_Escape and self.region_mode:
            self.set_region_mode(False)
        elif event.key() == Qt.Key_Escape and self.view_mode == "wide":
            self.set_view_mode(self._pre_wide_mode)
        else:
            super().keyPressEvent(event)

    def closeEvent(self, event):
        if not self._confirm_discard_changes():
            event.ignore()
            return

        # 지금 모드가 single/two면, 그 시점의 창 크기를 그 모드의 최신 기억값으로 반영
        if self.view_mode in ("single", "two"):
            self._mode_geometry[self.view_mode] = QRect(self.normalGeometry())

        # 다음 실행 때 시작할 모드 — Wide는 모니터 상황에 따라 매번 새로 계산해야 하므로
        # 저장 대상에서 제외하고, Wide로 들어가기 직전에 있던 모드를 대신 저장한다
        mode_to_save = self.view_mode if self.view_mode != "wide" else self._pre_wide_mode
        self.settings.setValue("view_mode", mode_to_save)

        if self._mode_geometry.get("single") is not None:
            self.settings.setValue("single_geometry", self._mode_geometry["single"])
        if self._mode_geometry.get("two") is not None:
            self.settings.setValue("two_geometry", self._mode_geometry["two"])

        self.settings.setValue("window_geometry", self.saveGeometry())
        super().closeEvent(event)

    def print_current_page(self):
        if not self.doc:
            return
        if self.page_input.hasFocus():
            # 쪽 번호 입력칸에서의 Enter는 이동 전용 — 만약을 위한 이중 안전장치
            return
        if self.view_mode in ("two", "wide") and not self.selected_pages:
            # Two/Wide 모드에서는 페이지를 클릭으로 선택하기 전까지 Enter가 아무 동작도 하지 않는다
            return

        # 선택된 페이지들을(여러 장이면 쪽 순서대로) 전부 인쇄. 선택된 게 없으면(Single 모드)
        # 지금 보고 있는 한 장만 인쇄한다.
        pages_to_print = sorted(self.selected_pages) if self.selected_pages else [self.current_page]

        from PyQt5.QtGui import QPainter
        from PyQt5.QtPrintSupport import QPrinter

        printer = QPrinter(QPrinter.HighResolution)
        # 인쇄 대화상자(Ctrl+P)에서 마지막으로 선택했던 프린터가 있으면 그걸 그대로 이어서 사용
        preferred_printer = self.settings.value("preferred_printer", None)
        if preferred_printer:
            printer.setPrinterName(preferred_printer)
        # 프린터 대기열에 표시되는 인쇄 작업 이름을 실제 파일명으로 지정 (기본값 "document1" 방지)
        doc_name = os.path.basename(self.current_file_path) if self.current_file_path else APP_TITLE
        printer.setDocName(doc_name)

        painter = QPainter(printer)
        if not painter.isActive():
            # 프린터를 열지 못한 경우(드라이버 문제·오프라인·권한 등). 이걸 확인하지 않으면
            # 아무것도 인쇄되지 않았는데 "인쇄 완료"라고 안내하게 된다.
            _pname = printer.printerName()
            QMessageBox.warning(self, "인쇄",
                                "프린터에 연결하지 못했습니다."
                                + (f"\n{_pname}" if _pname else "")
                                + "\n\n프린터가 켜져 있고 연결되어 있는지 확인해 주세요.")
            self.status_label.setText("인쇄하지 못했습니다 (프린터 연결 실패)")
            return
        page_rect = QRect(painter.viewport())  # 물리적 한 면의 전체 영역 (기준값으로 한 번만 저장)
        # Ctrl+P 대화상자에서 마지막으로 설정했던 "페이지 번호" 옵션이 있으면 그대로 이어서 적용
        pn = self._read_page_number_settings()

        # 인쇄 진행바: Ctrl+P 인쇄와 똑같이, 실제로 시간이 좀 걸릴 때만(0.7초 넘어가면) 저절로
        # 나타난다. 이전엔 이 즉시인쇄 경로에 진행 표시가 전혀 없어서, 화면이 잠깐 멈춘 것처럼
        # 보이고 뭐가 되고 있는지 알 수 없다는 문제가 있었다.
        progress = QProgressDialog("인쇄 준비 중...", "취소", 0, len(pages_to_print), self)
        progress.setWindowTitle("인쇄")
        attach_paw_bar(progress, self.animal_key)
        progress.setWindowModality(Qt.WindowModal)
        progress.setMinimumDuration(700)
        progress.setValue(0)

        for i, page_idx in enumerate(pages_to_print):
            progress.setLabelText(f"{i + 1} / {len(pages_to_print)}쪽 인쇄 중...")
            progress.setValue(i)
            QApplication.processEvents()
            if progress.wasCanceled():
                try:
                    printer.abort()   # 이미 넘긴 쪽까지 그대로 인쇄되지 않도록 작업 자체를 버린다
                except Exception:
                    pass
                painter.end()
                self.status_label.setText("인쇄가 취소되었습니다")
                return
            self._draw_page_in_rect(painter, page_rect, page_idx + 1, **pn)  # 1-index로 변환
            if i < len(pages_to_print) - 1:
                printer.newPage()
        painter.end()
        progress.setValue(len(pages_to_print))

        if len(pages_to_print) == 1:
            self.status_label.setText(f"{pages_to_print[0] + 1}쪽 인쇄 완료")
            self.show_done_stamp("인쇄 완료")
        else:
            page_list_str = ", ".join(str(p + 1) for p in pages_to_print)
            self.status_label.setText(f"{len(pages_to_print)}쪽 인쇄 완료 ({page_list_str})")
            self.show_done_stamp("인쇄 완료")

    def open_print_dialog(self):
        if not self.doc:
            return
        dialog = PrintOptionsDialog(self, len(self.doc), self.current_page + 1)
        if dialog.exec_() == QDialog.Accepted:
            self._execute_print(dialog)

    def open_image_export_dialog(self):
        if not self.doc:
            return
        dialog = ImageExportDialog(
            self, len(self.doc), self.current_page + 1, bool(self.selected_pages)
        )
        if dialog.exec_() == QDialog.Accepted:
            self._execute_image_export(dialog)

    def _execute_image_export(self, dialog: "ImageExportDialog"):
        selected_1indexed = [p + 1 for p in self.selected_pages]
        pages = dialog.get_page_list(self.current_page + 1, selected_1indexed)
        if not pages:
            return

        start_dir = self.settings.value("image_export_dir", "") or (
            os.path.dirname(self.current_file_path) if self.current_file_path else ""
        )
        picked_dir = QFileDialog.getExistingDirectory(self, "이미지 저장 위치 선택", start_dir)
        if not picked_dir:
            return
        self.settings.setValue("image_export_dir", picked_dir)

        fmt = dialog.get_format()
        scale = dialog.get_dpi() / 72.0  # PDF의 1pt = 1/72인치라서 DPI/72가 곧 렌더링 배율
        base_name = (
            os.path.splitext(os.path.basename(self.current_file_path))[0]
            if self.current_file_path else "제목없음"
        )
        # 이미지가 여러 장 쏟아져서 고른 폴더를 어지럽히지 않도록, 그 안에 문서 이름으로
        # 하위 폴더를 만들고 그 안에 저장한다. 같은 이름의 폴더가 이미 있으면 뒤에 (2), (3)…을
        # 붙여서 예전에 뽑아둔 결과와 안 섞이게 한다.
        out_dir = os.path.join(picked_dir, base_name)
        suffix = 2
        while os.path.exists(out_dir):
            out_dir = os.path.join(picked_dir, f"{base_name} ({suffix})")
            suffix += 1
        os.makedirs(out_dir, exist_ok=True)
        # 파일명 자릿수는 전체 쪽수 기준으로 맞춰서(예: 007.png), 탐색기에서 봤을 때
        # 1, 10, 100 순서가 아니라 001, 010, 100처럼 보기 좋은 순서로 정렬되게 한다.
        digits = max(3, len(str(len(self.doc))))
        targets = [
            (page_num, os.path.join(out_dir, f"{base_name}_{page_num:0{digits}d}.{fmt}"))
            for page_num in pages
        ]

        # 같은 이름의 파일이 이미 있으면 조용히 덮어쓰지 않고 먼저 물어본다
        existing = [path for _n, path in targets if os.path.exists(path)]
        if existing:
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Question)
            box.setWindowTitle("이미지로 내보내기")
            box.setText(f"저장 폴더에 같은 이름의 파일이 {len(existing)}개 이미 있습니다.\n덮어쓸까요?")
            yes_btn = box.addButton("덮어쓰기", QMessageBox.YesRole)
            no_btn = box.addButton("취소", QMessageBox.NoRole)
            box.setDefaultButton(no_btn)  # 기존 파일을 잃는 동작이라 기본 선택은 안전한 쪽(취소)
            box.exec_()
            if box.clickedButton() is not yes_btn:
                return

        progress = QProgressDialog("이미지로 저장하는 중...", "취소", 0, len(targets), self)
        progress.setWindowTitle("이미지로 내보내기")
        attach_paw_bar(progress, self.animal_key)
        progress.setWindowModality(Qt.WindowModal)
        progress.setMinimumDuration(400)

        saved = 0
        failed = []
        for i, (page_num, out_path) in enumerate(targets):
            progress.setLabelText(f"{i + 1} / {len(targets)}쪽 저장 중...")
            progress.setValue(i)
            QApplication.processEvents()
            if progress.wasCanceled():
                break
            try:
                pix = self.doc[page_num - 1].get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                if fmt == "png":
                    data = pix.tobytes("png")
                else:
                    try:
                        data = pix.tobytes("jpg", jpg_quality=90)
                    except TypeError:  # jpg_quality 인자가 없는 오래된 PyMuPDF
                        data = pix.tobytes("jpg")
                # pix.save(경로) 대신 파이썬으로 직접 써서, 한글·특수문자 경로에서도 안전하게 저장한다
                with open(out_path, "wb") as f:
                    f.write(data)
                saved += 1
            except Exception:
                failed.append(page_num)
            finally:
                pix = None  # 고해상도 이미지가 다음 쪽으로 넘어가기 전에 메모리에서 바로 풀리도록
        progress.setValue(len(targets))

        if saved == 0:
            self.status_label.setText("이미지 내보내기가 취소되었습니다" if not failed else "이미지 저장에 실패했습니다")
            return
        msg = f"{saved}개 쪽을 이미지로 저장했습니다 ({out_dir})"
        if failed:
            msg += f" — 실패: {', '.join(str(p) for p in failed)}쪽"
        self.status_label.setText(msg)
        self.show_done_stamp("이미지 저장 완료")

    def _get_page_words(self, page_idx: int):
        """해당 페이지의 단어별 (x0,y0,x1,y1,text,block_no,line_no)를 PDF pt 좌표로 반환(캐시됨).
        block_no/line_no는 PyMuPDF가 매긴 읽는 순서 정보라서, 나중에 텍스트를 이어붙일 때
        줄바꿈을 넣을지 판단하는 데 쓴다."""
        if page_idx in self._word_cache:
            return self._word_cache[page_idx]
        words = []
        try:
            for w in self.doc[page_idx].get_text("words"):
                x0, y0, x1, y1, text, block_no, line_no = w[0], w[1], w[2], w[3], w[4], w[5], w[6]
                words.append((x0, y0, x1, y1, text, block_no, line_no))
        except Exception:
            words = []
        self._word_cache[page_idx] = words
        # 텍스트 선택은 지금 보고 있는 쪽 근처에서만 쓰이므로 캐시를 많이 들고 있을 필요가
        # 없다. 상한을 안 두면 900쪽짜리 문서를 훑을 때 수십 MB까지 계속 쌓이므로,
        # 넘치면 가장 먼저 넣은 것부터 버린다(파이썬 dict는 삽입 순서를 유지한다).
        while len(self._word_cache) > self._word_cache_limit:
            self._word_cache.pop(next(iter(self._word_cache)))
        return words

    def _get_page_links(self, page_idx: int):
        """해당 페이지의 링크 목록을 [((x0,y0,x1,y1), kind, target), ...]로 반환(PDF pt 좌표, 캐시됨).
        kind는 "goto"(문서 내 다른 페이지로 이동, target=0-index 페이지 번호) 또는
        "uri"(외부 링크, target=URL 문자열)."""
        if page_idx in self._link_cache:
            return self._link_cache[page_idx]
        links = []
        try:
            for l in self.doc[page_idx].get_links():
                rect = l.get("from")
                if rect is None:
                    continue
                kind = l.get("kind")
                if kind == fitz.LINK_GOTO:
                    target_page = l.get("page")
                    if target_page is not None and target_page >= 0:
                        links.append(((rect.x0, rect.y0, rect.x1, rect.y1), "goto", target_page))
                elif kind == fitz.LINK_URI:
                    uri = l.get("uri")
                    if uri:
                        links.append(((rect.x0, rect.y0, rect.x1, rect.y1), "uri", uri))
        except Exception:
            links = []
        self._link_cache[page_idx] = links
        while len(self._link_cache) > self._word_cache_limit:  # 같은 한도(최근 페이지 위주)를 재사용
            self._link_cache.pop(next(iter(self._link_cache)))
        return links

    def _handle_link_click(self, x: int, y: int) -> bool:
        """(x,y) 지점이 지금 화면에 그려진 링크 영역 위라면 그 링크를 실행한다.
        내부 링크(goto)는 그 페이지로 이동, 외부 링크(uri)는 기본 브라우저로 연다.
        실제로 처리한 링크가 있으면 True, 없으면 False."""
        pos = QPointF(x, y)
        for rect, kind, target, _page_idx in self._link_regions_px:
            if rect.contains(pos):
                if kind == "goto":
                    self._navigate_to(target)
                elif kind == "uri":
                    QDesktopServices.openUrl(QUrl(target))
                return True
        return False

    def _render_page_image(self, page_num_1indexed: int, scale: float = 3.0) -> QImage:
        page = self.doc[page_num_1indexed - 1]
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale))
        return QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()

    def _read_page_number_settings(self) -> dict:
        """Ctrl+P 대화상자에서 마지막으로 저장해둔 페이지 번호 설정을 읽어온다.
        (Enter 즉시인쇄에서도 같은 설정을 그대로 이어서 쓰기 위함)"""
        return {
            "show_number": self.settings.value("page_number_enabled", False, type=bool),
            "number_position": self.settings.value("page_number_position", "bottom_center"),
            "number_format": self.settings.value("page_number_format", "number"),
            "font_family": self.settings.value("page_number_font_family", "맑은 고딕"),
            "font_size_pt": self.settings.value("page_number_font_size", 12, type=int),
            "margin_pt": self.settings.value("page_number_margin", 12, type=int),
        }

    def _draw_page_in_rect(
        self, painter, target_rect: QRect, page_num_1indexed: int,
        show_number: bool = False, number_position: str = "bottom_center",
        number_format: str = "number", font_family: str = "맑은 고딕",
        font_size_pt: float = 12, margin_pt: float = 12,
    ):
        """페이지 하나를 target_rect 안에 비율 유지한 채 가운데 맞춰 그린다.
        원본 PDF는 건드리지 않고, show_number가 True면 실제로 그려진 페이지 이미지 위에만
        지정한 서식/글꼴/크기/여백으로 페이지 번호를 덧씌워 그린다."""
        img = self._render_page_image(page_num_1indexed)
        scaled_size = img.size()
        scaled_size.scale(target_rect.size(), Qt.KeepAspectRatio)
        x_off = target_rect.x() + (target_rect.width() - scaled_size.width()) // 2
        y_off = target_rect.y() + (target_rect.height() - scaled_size.height()) // 2
        painter.save()
        painter.setViewport(x_off, y_off, scaled_size.width(), scaled_size.height())
        painter.setWindow(img.rect())
        painter.drawImage(0, 0, img)
        painter.restore()
        if show_number:
            page = self.doc[page_num_1indexed - 1]
            page_height_pt = page.rect.height
            page_rect = QRect(x_off, y_off, scaled_size.width(), scaled_size.height())
            px_per_pt = (scaled_size.height() / page_height_pt) if page_height_pt else 1.0
            text = _format_page_number(number_format, page_num_1indexed, len(self.doc))
            _draw_page_number_overlay(
                painter, page_rect, text, number_position,
                font_family, font_size_pt, margin_pt, px_per_pt,
            )

    def _execute_print(self, dialog: "PrintOptionsDialog"):
        printer_name = dialog.get_printer_name()
        if not printer_name:
            QMessageBox.warning(self, "인쇄", "사용 가능한 프린터가 없습니다.")
            return

        pages = dialog.get_page_list()  # 1부터 시작하는 페이지 번호 목록
        if not pages:
            return

        # 이번에 고른 프린터를 기억해둬서, 이후 Enter 즉시인쇄도 이 프린터를 계속 쓰도록 함
        self.settings.setValue("preferred_printer", printer_name)
        # 페이지 번호 옵션(서식/글꼴/크기/여백 포함)도 함께 기억해서, Enter 즉시인쇄에서도 이어서 적용되도록 함
        pn = {
            "show_number": dialog.get_page_number_enabled(),
            "number_position": dialog.get_page_number_position(),
            "number_format": dialog.get_page_number_format(),
            "font_family": dialog.get_page_number_font_family(),
            "font_size_pt": dialog.get_page_number_font_size(),
            "margin_pt": dialog.get_page_number_margin(),
        }
        self.settings.setValue("page_number_enabled", pn["show_number"])
        self.settings.setValue("page_number_position", pn["number_position"])
        self.settings.setValue("page_number_format", pn["number_format"])
        self.settings.setValue("page_number_font_family", pn["font_family"])
        self.settings.setValue("page_number_font_size", pn["font_size_pt"])
        self.settings.setValue("page_number_margin", pn["margin_pt"])

        # [용지/트레이 설정]을 거쳤다면 그 QPrinter를 그대로 쓴다. (setPrinterName을 다시 부르면 일부
        # 드라이버에서 방금 정한 용지/트레이 설정이 기본값으로 초기화되므로 부르지 않는다)
        printer = dialog.get_configured_printer()
        if printer is None:
            printer = QPrinter(QPrinter.HighResolution)
            printer.setPrinterName(printer_name)
        printer.setOrientation(dialog.get_orientation())
        # 프린터 대기열/스풀러에 표시되는 인쇄 작업 이름을 실제 파일명으로 지정.
        # 지정하지 않으면 Qt가 기본값으로 "document1" 같은 걸 써버려서, 여러 파일을
        # 인쇄할 때 대기열에서 어떤 게 어떤 파일인지 구분이 안 되는 문제가 있었다.
        doc_name = os.path.basename(self.current_file_path) if self.current_file_path else APP_TITLE
        printer.setDocName(doc_name)
        try:
            printer.setCopyCount(dialog.get_copies())
        except Exception:
            pass  # 일부 프린터/드라이버가 부수 지정을 지원하지 않으면 무시됨(항상 1부만 인쇄)
        try:
            printer.setDuplex(dialog.get_duplex_mode())
        except Exception:
            pass  # 프린터/드라이버가 양면 인쇄를 지원하지 않으면 무시됨

        painter = QPainter(printer)
        if not painter.isActive():
            # 프린터를 열지 못한 경우(드라이버 문제·오프라인·권한 등). 이걸 확인하지 않으면
            # 아무것도 인쇄되지 않았는데 "인쇄 완료"라고 안내하게 된다.
            _pname = printer_name
            QMessageBox.warning(self, "인쇄",
                                "프린터에 연결하지 못했습니다."
                                + (f"\n{_pname}" if _pname else "")
                                + "\n\n프린터가 켜져 있고 연결되어 있는지 확인해 주세요.")
            self.status_label.setText("인쇄하지 못했습니다 (프린터 연결 실패)")
            return
        page_rect = QRect(painter.viewport())  # 물리적 한 면의 전체 영역 (기준값으로 한 번만 저장)
        two_up = dialog.get_two_up()

        # 인쇄 진행바: 실제로 어느 정도 시간이 걸릴 때만(0.7초 넘게 걸리면) 저절로 나타난다.
        # 페이지 수가 아니라 '실제 걸린 시간' 기준으로 판단하므로, 몇 쪽 안 되지만 고해상도라
        # 오래 걸리는 경우에도 잘 동작한다. 진행바의 취소 버튼으로 중간에 멈출 수도 있다.
        total_steps = ((len(pages) + 1) // 2) if two_up else len(pages)
        progress = QProgressDialog("인쇄 준비 중...", "취소", 0, total_steps, self)
        progress.setWindowTitle("인쇄")
        attach_paw_bar(progress, self.animal_key)
        progress.setWindowModality(Qt.WindowModal)
        progress.setMinimumDuration(700)
        progress.setValue(0)
        cancelled = False

        if two_up:
            gap = max(1, page_rect.width() // 50)
            half_w = (page_rect.width() - gap) // 2
            left_rect = QRect(page_rect.x(), page_rect.y(), half_w, page_rect.height())
            right_rect = QRect(page_rect.x() + half_w + gap, page_rect.y(), half_w, page_rect.height())

            pairs = [pages[i:i + 2] for i in range(0, len(pages), 2)]
            for i, pair in enumerate(pairs):
                progress.setLabelText(f"{i + 1} / {len(pairs)}면 인쇄 중...")
                progress.setValue(i)
                QApplication.processEvents()
                if progress.wasCanceled():
                    cancelled = True
                    break
                self._draw_page_in_rect(painter, left_rect, pair[0], **pn)
                if len(pair) == 2:
                    self._draw_page_in_rect(painter, right_rect, pair[1], **pn)
                if i < len(pairs) - 1:
                    printer.newPage()
        else:
            for i, page_num in enumerate(pages):
                progress.setLabelText(f"{i + 1} / {len(pages)}쪽 인쇄 중...")
                progress.setValue(i)
                QApplication.processEvents()
                if progress.wasCanceled():
                    cancelled = True
                    break
                self._draw_page_in_rect(painter, page_rect, page_num, **pn)
                if i < len(pages) - 1:
                    printer.newPage()

        progress.setValue(total_steps)
        if cancelled:
            # 취소해도 이미 프린터로 넘어간 쪽은 그대로 인쇄되던 문제 — 인쇄 작업 자체를 버린다.
            # (abort()는 painter.end()보다 먼저 불러야 한다. 드라이버에 따라 스풀러에 이미
            #  넘어간 일부는 그래도 나올 수 있다.)
            try:
                printer.abort()
            except Exception:
                pass
        painter.end()
        if cancelled:
            self.status_label.setText("인쇄가 취소되었습니다")
        else:
            self.status_label.setText(f"{len(pages)}쪽 인쇄 완료 ({printer_name})")
            self.show_done_stamp("인쇄 완료")


def _rounded_rect_path(x, y, w, h, r):
    path = QPainterPath()
    path.addRoundedRect(QRectF(x, y, w, h), r, r)
    return path


def _rounded_page_path(x, y, w, h, fold, radius):
    path = QPainterPath()
    path.moveTo(x + radius, y)
    path.lineTo(x + w - fold, y)
    path.lineTo(x + w, y + fold)
    path.lineTo(x + w, y + h - radius)
    path.quadTo(x + w, y + h, x + w - radius, y + h)
    path.lineTo(x + radius, y + h)
    path.quadTo(x, y + h, x, y + h - radius)
    path.lineTo(x, y + radius)
    path.quadTo(x, y, x + radius, y)
    path.closeSubpath()
    return path


def _directional_shadow(painter, path_fn, x, y, w, h, layers, max_grow, base_alpha):
    """그림자를 오른쪽(3시)·아래쪽(6시) 방향으로만 번지게 한다. 좌상단 위치는 그대로 두고
    폭/높이만 늘려서 오른쪽·아래쪽 가장자리만 확장하므로, 위·왼쪽에는 그림자가 생기지 않는다."""
    for i in range(layers, 0, -1):
        t = i / layers
        grow = max_grow * t
        alpha = int(base_alpha * (1 - t)) + 3
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor(0, 0, 0, alpha))
        painter.drawPath(path_fn(x, y, w + grow, h + grow))


def _draw_logo_page(painter, x, y, w, h, fold, radius, top_color, bottom_color, fold_color):
    grad = QLinearGradient(x, y, x, y + h)
    grad.setColorAt(0, QColor(top_color))
    grad.setColorAt(1, QColor(bottom_color))
    painter.setPen(Qt.NoPen)
    painter.setBrush(QBrush(grad))
    painter.drawPath(_rounded_page_path(x, y, w, h, fold, radius))

    painter.setBrush(QColor(fold_color))
    painter.drawPolygon(QPolygon([
        QPoint(int(x + w - fold), int(y)),
        QPoint(int(x + w), int(y + fold)),
        QPoint(int(x + w - fold), int(y + fold)),
    ]))

    # 상단 은은한 광택
    hl = QLinearGradient(x, y, x, y + h * 0.35)
    hl.setColorAt(0, QColor(255, 255, 255, 90))
    hl.setColorAt(1, QColor(255, 255, 255, 0))
    painter.setBrush(QBrush(hl))
    painter.setClipPath(_rounded_page_path(x, y, w, h, fold, radius))
    painter.drawRect(int(x), int(y), int(w), int(h * 0.4))
    painter.setClipping(False)


def _logo_content_lines(painter, x, y, w, color, ratios, gap=20, h=8):
    painter.setBrush(QColor(color))
    for i, r in enumerate(ratios):
        painter.drawRoundedRect(int(x), int(y + i * gap), int(w * r), h, h // 2, h // 2)


def build_splash_pixmap() -> QPixmap:
    """
    스플래시 카드 로고를 만든다.
    스크립트와 같은 폴더(또는 exe와 같이 번들된)에 logo.png 파일이 있으면, 별도 가공 없이
    파일에 있는 그대로 사용한다(크롭·리사이즈 등 아무 처리도 하지 않음 — 실제로 보여줄
    모습은 logo.png 자체에서 온전히 결정됨). 파일이 없으면 아래의 도형 기반 로고로
    자동 대체된다 — 파일을 아직 안 올려두셨어도 항상 정상 동작.
    """
    animal_logo = animal_pixmap(saved_animal(), "logo")
    if not animal_logo.isNull():
        return animal_logo
    external_path = resource_path(LOGO_PNG_FILENAME)
    if os.path.isfile(external_path):
        external_pix = QPixmap(external_path)
        if not external_pix.isNull():
            return external_pix

    return _build_vector_splash_pixmap()


def _autocrop_transparent(pix: QPixmap) -> QPixmap:
    """이미지 가장자리의 투명한 여백을 잘라내고, 실제로 보이는 그림 영역만 남긴다."""
    img = pix.toImage().convertToFormat(QImage.Format_ARGB32)
    w, h = img.width(), img.height()
    left, top, right, bottom = w, h, -1, -1
    for y in range(h):
        row_has_content = False
        for x in range(w):
            if (img.pixel(x, y) >> 24) & 0xFF:  # 알파 채널
                row_has_content = True
                if x < left:
                    left = x
                if x > right:
                    right = x
        if row_has_content:
            if y < top:
                top = y
            bottom = y
    if right < left or bottom < top:
        return pix  # 완전히 투명한 이미지면 원본 그대로
    return pix.copy(left, top, right - left + 1, bottom - top + 1)


def _build_vector_splash_pixmap() -> QPixmap:
    """
    겹쳐진 두 장의 문서를 담은, 화면 위에 떠 있는 듯한 카드 로고 (도형으로 직접 그림).
    카드 바깥쪽 배경은 완전히 투명 — 프로그램 창(SplashCard)이 반투명 배경으로 띄워야
    실제로 바탕화면 위에 뜬 것처럼 보인다(build_splash_pixmap 단독으로는 그냥 알파 채널이 있는
    이미지일 뿐). 그림자는 오른쪽·아래쪽으로만 번지도록 해서 입체감을 준다.
    텍스트는 전혀 쓰지 않으므로 폰트 엔진(첫 텍스트 렌더링 지연)과 무관하게 항상 즉시 그려진다.
    """
    card_w, card_h = 360, 220
    margin = 40  # 카드 바깥 그림자가 번질 여유 공간(투명)
    width, height = card_w + margin * 2, card_h + margin * 2

    pix = QPixmap(width, height)
    pix.fill(Qt.transparent)

    painter = QPainter(pix)
    painter.setRenderHint(QPainter.Antialiasing)

    card_x, card_y = margin, margin
    card_r = 22

    def card_path_fn(x, y, w, h):
        return _rounded_rect_path(x, y, w, h, card_r)

    # 카드 전체 그림자 (오른쪽·아래쪽으로만)
    _directional_shadow(painter, card_path_fn, card_x, card_y, card_w, card_h,
                         layers=10, max_grow=22, base_alpha=13)

    # 카드 배경(방사형 그라디언트, 둥근 모서리)
    rg = QRadialGradient(card_x + card_w / 2, card_y + card_h * 0.42, card_w * 0.8)
    rg.setColorAt(0, QColor("#3D63A8"))
    rg.setColorAt(1, QColor("#254A85"))
    painter.setPen(Qt.NoPen)
    painter.setBrush(QBrush(rg))
    painter.drawPath(card_path_fn(card_x, card_y, card_w, card_h))

    # 카드 안 문서 두 장 (각각 자체 그림자, 오른쪽·아래쪽으로만)
    page_w, page_h = 118, 156
    cx, cy = card_x + card_w // 2, card_y + card_h // 2
    fold = 26
    radius = 10

    back_x, back_y = cx - page_w // 2 + 20, cy - page_h // 2 - 14
    front_x, front_y = cx - page_w // 2 - 14, cy - page_h // 2 + 14

    def page_path_fn(x, y, w, h):
        return _rounded_page_path(x, y, w, h, fold, radius)

    _directional_shadow(painter, page_path_fn, back_x, back_y, page_w, page_h,
                         layers=5, max_grow=10, base_alpha=10)
    _draw_logo_page(painter, back_x, back_y, page_w, page_h, fold, radius, "#E7ECF7", "#C9D6EE", "#AEC0E8")

    _directional_shadow(painter, page_path_fn, front_x, front_y, page_w, page_h,
                         layers=7, max_grow=14, base_alpha=14)
    _draw_logo_page(painter, front_x, front_y, page_w, page_h, fold, radius, "#FFFFFF", "#EDF1FA", "#D3DEF2")

    _logo_content_lines(painter, front_x + 18, front_y + 32, page_w - 36, "#8B9CC2", [1.0, 0.7, 1.0], gap=20, h=8)

    painter.end()
    return pix


def _compositing_available() -> bool:
    """투명 창(WA_TranslucentBackground)이 제대로 보이는 환경인지. QApplication 생성 후 호출.
    Windows: 항상 가능. Wayland: 컴포지터가 곧 디스플레이 서버라 항상 가능.
    X11: 창 합성기가 실행 중인지 X 서버에 한 번 물어본다(1ms 안팎). 확인에 실패하면 False(흰 배경)."""
    if sys.platform == "win32":
        return True
    if not sys.platform.startswith("linux"):
        return False
    try:
        plat = QApplication.platformName().lower()
    except Exception:
        return False
    if plat.startswith("wayland"):
        return True
    if plat != "xcb":
        return False
    try:   # 1) PyQt5의 X11 확장 모듈이 있으면 그것으로
        from PyQt5.QtX11Extras import QX11Info
        return bool(QX11Info.isCompositingManagerRunning())
    except Exception:
        pass
    try:   # 2) 없으면 libX11에 직접: 화면 0의 _NET_WM_CM_S0 선택 소유자가 있으면 합성기 실행 중
        import ctypes, ctypes.util
        name = ctypes.util.find_library("X11")
        if not name:
            return False
        x = ctypes.cdll.LoadLibrary(name)
        x.XOpenDisplay.restype = ctypes.c_void_p
        x.XOpenDisplay.argtypes = [ctypes.c_char_p]
        x.XDefaultScreen.argtypes = [ctypes.c_void_p]
        x.XInternAtom.restype = ctypes.c_ulong
        x.XInternAtom.argtypes = [ctypes.c_void_p, ctypes.c_char_p, ctypes.c_int]
        x.XGetSelectionOwner.restype = ctypes.c_ulong
        x.XGetSelectionOwner.argtypes = [ctypes.c_void_p, ctypes.c_ulong]
        x.XCloseDisplay.argtypes = [ctypes.c_void_p]
        dpy = x.XOpenDisplay(None)
        if not dpy:
            return False
        try:
            atom = x.XInternAtom(dpy, f"_NET_WM_CM_S{x.XDefaultScreen(dpy)}".encode(), 0)
            return x.XGetSelectionOwner(dpy, atom) != 0
        finally:
            x.XCloseDisplay(dpy)
    except Exception:
        return False


class SplashCard(QWidget):
    """
    로고 카드를 프레임 없는 창에 그려서 보여주는 스플래시.

    Windows: 투명 배경 창(WA_TranslucentBackground)으로 띄워서, 실제 바탕화면 위에
    카드가 떠 있는 것처럼 보이게 한다 (QSplashScreen은 불투명 배경이라 이 효과를 못 냄).

    리눅스: 이 투명 효과는 데스크톱 컴포지팅이 켜져 있어야만 제대로 보이고, 꺼져 있으면
    카드 자체가 안 보이는 문제가 있었다. 그래서 띄우기 직전에 컴포지팅 여부를 한 번 확인해
    (_compositing_available), 켜져 있을 때만 투명 창으로, 아니면(또는 확인 실패 시)
    흰 배경으로 채운 평범한(불투명) 작은 창으로 띄운다.
    """

    def __init__(self):
        super().__init__()
        self.setWindowFlags(Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.Tool)
        self._use_translucent = _compositing_available()
        if self._use_translucent:
            self.setAttribute(Qt.WA_TranslucentBackground)
        self._pixmap = build_splash_pixmap()
        key = saved_animal()
        self._animated = not animal_pixmap(key, "logo").isNull()   # 동물 로고일 때만 톡 튀어나오는 등장
        # 튀어 오를 때 위로 넘치는 자리(위)와 바닥 그림자 자리(아래)
        self._pad_top, self._pad_bottom = (40, 22) if self._animated else (0, 0)
        self.setFixedSize(self._pixmap.width() + (24 if self._animated else 0),
                          self._pixmap.height() + self._pad_top + self._pad_bottom)
        # 1.40부터 로고는 처음부터 다 보인 정지 상태로 뜨고, 메인창이 뜨는 순간 바로 사라진다.
        # (등장/퇴장 애니메이션 중에는 메인창을 만들 수 없어 시작이 늦어지고, 퇴장 중에 메인창이
        #  보이면 빈 화면 가운데 친구와 로고가 겹쳐 두 마리가 보였기 때문)
        self._center_on_screen()

    def _center_on_screen(self):
        screen = QApplication.primaryScreen()
        if screen is None:
            return
        geo = screen.geometry()
        x = geo.x() + (geo.width() - self.width()) // 2
        y = geo.y() + (geo.height() - self.height()) // 2
        self.move(x, y)

    def paintEvent(self, event):
        painter = QPainter(self)
        if not self._use_translucent:
            painter.fillRect(self.rect(), QColor("white"))
        if not self._animated:
            painter.drawPixmap(0, 0, self._pixmap)
            return
        painter.setRenderHint(QPainter.SmoothPixmapTransform)
        painter.setRenderHint(QPainter.Antialiasing)
        pw, ph = self._pixmap.width(), self._pixmap.height()
        base_x, base_y = self.width() / 2, self._pad_top + ph
        painter.setPen(Qt.NoPen)                      # 바닥 그림자
        painter.setBrush(QColor(0, 0, 0, 40))
        sw = pw * 0.5
        painter.drawEllipse(QRectF(base_x - sw / 2, base_y + 2, sw, 12))
        painter.drawPixmap(QPointF(base_x - pw / 2, base_y - ph), self._pixmap)


def _install_crash_handler():
    """PyInstaller로 묶은 창 모드 앱은 콘솔이 없어서, 처리되지 않은 예외가 나면
    아무 설명 없이 조용히 죽어버린다(사용자 입장에서는 "오류를 뿜고 멈추는" 것처럼 보임).
    여기서 대신 받아서 안내창을 띄우고, 가능하면 프로그램은 계속 쓸 수 있게 한다."""
    seen = set()        # 이미 안내한 오류 (화면을 그릴 때마다 같은 오류가 반복돼 창이 쌓이는 것 방지)
    showing = [False]   # 안내창을 띄우는 동안 또 오류가 나도 창이 겹치지 않게

    def log_path():
        d = QStandardPaths.writableLocation(QStandardPaths.AppDataLocation) or tempfile.gettempdir()
        os.makedirs(d, exist_ok=True)
        return os.path.join(d, "error.log")

    def handle_exception(exc_type, exc_value, exc_tb):
        if issubclass(exc_type, KeyboardInterrupt):
            sys.__excepthook__(exc_type, exc_value, exc_tb)
            return
        tb_text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        print(tb_text, file=sys.stderr)
        path = ""
        try:    # 기록 파일에는 반복 여부와 상관없이 매번 남긴다 (나중에 원인을 찾는 단서)
            path = log_path()
            with open(path, "a", encoding="utf-8") as f:
                f.write(f"\n===== {time.strftime('%Y-%m-%d %H:%M:%S')}  v{APP_VERSION} =====\n{tb_text}")
        except Exception:
            path = ""
        key = "".join(traceback.format_exception_only(exc_type, exc_value)) + \
              "".join(f"{fs.filename}:{fs.lineno}" for fs in traceback.extract_tb(exc_tb)[-3:])
        if key in seen or showing[0]:
            return      # 같은 오류는 한 번만 안내 (기록 파일에는 계속 쌓인다)
        seen.add(key)
        showing[0] = True
        try:
            QApplication.restoreOverrideCursor()
            QMessageBox.critical(
                None, "예상치 못한 오류가 발생했습니다",
                f"{exc_value}\n\n"
                "이 창을 닫아도 프로그램은 계속 실행됩니다. 같은 오류는 다시 안내하지 않습니다."
                + (f"\n\n자세한 내용이 아래 파일에 기록됩니다.\n{path}" if path else "")
            )
        except Exception:
            pass  # 메시지창 자체가 실패해도 최소한 콘솔/기록 파일에는 남도록 조용히 넘어감
        finally:
            showing[0] = False
    sys.excepthook = handle_exception


def _apply_fixed_palette(app: QApplication):
    """OS/데스크톱 테마(특히 리눅스의 GTK 테마, 다크 모드 등)에 따라 위젯 배경/글자색이
    제멋대로 바뀌는 걸 막기 위해, 항상 같은 팔레트로 고정한다. 이 앱은 개별 위젯에
    직접 스타일시트를 입혀둔 곳이 많은데, 그런 스타일이 없는 곳(기본 QLabel 글자색,
    다이얼로그 배경 등)은 시스템 테마를 그대로 물려받다 보니, 밝은 배경에 밝은 글자가
    겹쳐서 안 보이는 등 의도와 다르게 나타나는 문제가 있었다.
    'Fusion' 스타일은 OS 네이티브 테마를 전혀 참조하지 않는 Qt 내장 스타일이라,
    Windows에서 디자인한 색 그대로 어떤 OS에서도 동일하게 보장된다."""
    app.setStyle("Fusion")
    # QPalette()를 완전히 빈 채로 시작하면 Light/Dark/Midlight/Mid/Shadow 같은,
    # 직접 안 건드린 역할들이 Qt 기본값으로 남아서 서로 안 어울리는 조합이 된다.
    # 특히 Fusion 스타일은 "비활성화된 메뉴/버튼 글자"를 살짝 어긋난 두 색(그림자 색 +
    # 실제 글자색)을 겹쳐 그리는 엠보싱 방식으로 표현하는데, 이 둘의 짝이 안 맞으면
    # 그림자만 보이고 정작 글자는 안 보이는 것처럼 나타난다. 기준색 하나로 QPalette를
    # 만들면 Qt가 나머지 역할들을 그 기준색에서 논리적으로 파생시켜주므로 이 문제가 없다.
    set_theme(QSettings("MongPDFEditor", "MongPDFEditor").value("theme", DEFAULT_THEME))
    apply_app_theme(app)


def main():
    _install_crash_handler()
    # 자식 위젯을 네이티브 창(HWND)으로 승격시키지 않는다.
    # FadeMenu가 메뉴 창을 미리 만들려고 winId()를 부르는데(install_menu_fade), 그 순간 Qt가
    # "형제도 같이 네이티브로 만들어 z순서를 맞춘다"는 기본 동작 때문에 메인창의 자식 위젯
    # (오른쪽 아래 친구 위젯, 완료 말풍선, 중앙 위젯)까지 전부 별도 HWND가 되어버린다.
    # 그러면 Windows가 창 단위로 마우스를 배분하게 되고, 부모 영역 밖으로 걸쳐 있으면서
    # 형제와 겹치는 친구 위젯이 클릭을 못 받는 일이 생긴다(파일 연결로 실행할 때 특히).
    # 이 속성은 위젯이 만들어지기 전에 켜야 한다.
    QApplication.setAttribute(Qt.AA_DontCreateNativeWidgetSiblings, True)
    app = QApplication(sys.argv)
    _apply_fixed_palette(app)

    # 동물 로고 카드를 (정지 상태로) 먼저 즉시 띄우고, 그동안 메인창을 숨긴 채 만든다.
    # 메인창이 뜨는 순간 로고는 바로 사라진다 (메인창 빈 화면 가운데 친구와 겹치지 않게).
    # (1.24~1.37 측정: 이 Windows PC에서는 프로그램이 처음 글자를 그릴 때 글꼴·엔진과 무관하게
    #  약 1초가 한 번 걸린다 — 로고가 떠 있는 동안 숨긴 메인창을 한 번 그려 보며 미리 치른다.)
    # SplashCard 자체가 플랫폼에 따라 투명/불투명을 알아서 선택하므로 항상 띄워도 안전하다.
    splash = SplashCard()
    splash.show()
    app.processEvents()  # 스플래시가 실제로 화면에 그려지도록 강제
    splash_shown_at = time.time()

    win = PDFClickPrinter()
    win.grab()           # 숨긴 채로 한 번 그려 본다 → 첫 글자 그리기 비용을 로고가 떠 있는 동안 치름

    # 빠른 PC에서 로고가 번쩍하고 지나가지 않도록 최소한은 보여 준다
    MIN_SPLASH_SECONDS = 0.5
    remaining = MIN_SPLASH_SECONDS - (time.time() - splash_shown_at)
    if remaining > 0:
        wait_loop = QEventLoop()
        QTimer.singleShot(int(remaining * 1000), wait_loop.quit)
        wait_loop.exec_()

    win.show()
    splash.close()       # 메인창이 뜨는 순간 로고는 사라짐
    QTimer.singleShot(150, win.maybe_first_run_theme)  # 첫 실행이면 테마 설정창부터

    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
