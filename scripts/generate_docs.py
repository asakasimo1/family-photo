"""
Family Photo Manager — 프로젝트 문서 자동 생성 스크립트
생성 파일:
  docs/01_기획서.pptx
  docs/02_요구사항정의서.xlsx
  docs/03_시스템설계서.pptx
  docs/04_WBS.xlsx
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter

DOCS_DIR = os.path.join(os.path.dirname(__file__), '..', 'docs')
os.makedirs(DOCS_DIR, exist_ok=True)

# ── 색상 팔레트 ──────────────────────────────────────────
C_NAVY   = RGBColor(0x1E, 0x3A, 0x5F)   # 진한 네이비
C_BLUE   = RGBColor(0x27, 0x74, 0xC0)   # 포인트 블루
C_LGRAY  = RGBColor(0xF2, 0xF4, 0xF8)   # 연한 회색 배경
C_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
C_DARK   = RGBColor(0x1A, 0x1A, 0x2E)
C_ACCENT = RGBColor(0x4C, 0xAF, 0x50)   # 녹색 강조

HEX_NAVY   = "1E3A5F"
HEX_BLUE   = "2774C0"
HEX_LGRAY  = "F2F4F8"
HEX_MGRAY  = "D0D7E3"
HEX_WHITE  = "FFFFFF"
HEX_GREEN  = "4CAF50"
HEX_YELLOW = "FFF3CD"
HEX_RED    = "FFEBEE"


# ════════════════════════════════════════════════════════
#  PPT 헬퍼
# ════════════════════════════════════════════════════════

def new_prs():
    prs = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)
    return prs

def blank_slide(prs):
    blank_layout = prs.slide_layouts[6]
    return prs.slides.add_slide(blank_layout)

def add_rect(slide, l, t, w, h, fill_hex, line_hex=None, line_width=0):
    shape = slide.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(fill_hex)
    if line_hex:
        shape.line.color.rgb = RGBColor.from_string(line_hex)
        shape.line.width = Pt(line_width)
    else:
        shape.line.fill.background()
    return shape

def add_text(slide, text, l, t, w, h, size=14, bold=False,
             color_hex="1A1A2E", align=PP_ALIGN.LEFT, italic=False):
    txBox = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor.from_string(color_hex)
    return txBox

def title_slide(prs, title, subtitle, date_str):
    sld = blank_slide(prs)
    # 배경
    add_rect(sld, 0, 0, 13.33, 7.5, HEX_NAVY)
    # 하단 컬러 밴드
    add_rect(sld, 0, 6.2, 13.33, 1.3, HEX_BLUE)
    # 장식 사각형
    add_rect(sld, 0, 0, 0.5, 7.5, "2774C0")
    # 제목
    add_text(sld, title, 1.0, 2.2, 11.0, 1.5, size=38, bold=True,
             color_hex=HEX_WHITE, align=PP_ALIGN.LEFT)
    # 부제
    add_text(sld, subtitle, 1.0, 3.8, 11.0, 0.8, size=18,
             color_hex="A8C4E0", align=PP_ALIGN.LEFT)
    # 날짜
    add_text(sld, date_str, 1.0, 6.5, 6.0, 0.5, size=13,
             color_hex=HEX_WHITE, align=PP_ALIGN.LEFT)
    return sld

def section_slide(prs, section_num, section_title):
    sld = blank_slide(prs)
    add_rect(sld, 0, 0, 13.33, 7.5, HEX_LGRAY)
    add_rect(sld, 0, 0, 0.8, 7.5, HEX_NAVY)
    add_rect(sld, 0.8, 2.8, 12.53, 1.9, HEX_WHITE)
    add_text(sld, f"Section {section_num:02d}", 1.2, 3.0, 10.0, 0.6,
             size=15, color_hex=HEX_BLUE, bold=True)
    add_text(sld, section_title, 1.2, 3.55, 10.0, 1.0,
             size=32, bold=True, color_hex=HEX_NAVY)
    return sld

def content_slide(prs, slide_title, bullets, note=""):
    sld = blank_slide(prs)
    # 상단 헤더
    add_rect(sld, 0, 0, 13.33, 1.1, HEX_NAVY)
    add_rect(sld, 0, 1.1, 13.33, 0.06, HEX_BLUE)
    add_text(sld, slide_title, 0.4, 0.18, 12.0, 0.75,
             size=22, bold=True, color_hex=HEX_WHITE)
    # 본문 배경
    add_rect(sld, 0, 1.16, 13.33, 6.34, HEX_LGRAY)

    y = 1.55
    for b in bullets:
        level = b.get('level', 0)
        txt   = b.get('text', '')
        sz    = b.get('size', 15 if level == 0 else 13)
        bold  = b.get('bold', level == 0)
        color = b.get('color', HEX_NAVY if level == 0 else "333355")
        indent = 0.5 + level * 0.4

        if txt == '---':
            add_rect(sld, 0.4, y + 0.1, 12.5, 0.04, HEX_MGRAY)
            y += 0.28
            continue

        prefix = "▪ " if level == 0 else "  – "
        add_text(sld, prefix + txt, indent, y, 12.3 - indent, 0.45,
                 size=sz, bold=bold, color_hex=color)
        y += b.get('gap', 0.42)

    if note:
        add_rect(sld, 0.3, 6.8, 12.7, 0.5, "FFF3CD")
        add_text(sld, "💡 " + note, 0.45, 6.82, 12.4, 0.42,
                 size=11, color_hex="7B5800", italic=True)
    return sld

def table_slide(prs, slide_title, headers, rows, col_widths=None):
    sld = blank_slide(prs)
    add_rect(sld, 0, 0, 13.33, 1.1, HEX_NAVY)
    add_rect(sld, 0, 1.1, 13.33, 0.06, HEX_BLUE)
    add_text(sld, slide_title, 0.4, 0.18, 12.0, 0.75,
             size=22, bold=True, color_hex=HEX_WHITE)
    add_rect(sld, 0, 1.16, 13.33, 6.34, HEX_LGRAY)

    n = len(headers)
    total_w = 12.5
    if col_widths is None:
        col_widths = [total_w / n] * n

    left_start = (13.33 - total_w) / 2
    row_h = 0.42
    hdr_h = 0.50
    top = 1.5

    # 헤더
    x = left_start
    for i, h in enumerate(headers):
        add_rect(sld, x, top, col_widths[i], hdr_h, HEX_NAVY)
        add_text(sld, h, x + 0.05, top + 0.07, col_widths[i] - 0.1, hdr_h - 0.1,
                 size=13, bold=True, color_hex=HEX_WHITE, align=PP_ALIGN.CENTER)
        x += col_widths[i]

    # 행
    for ri, row in enumerate(rows):
        y = top + hdr_h + ri * row_h
        bg = HEX_WHITE if ri % 2 == 0 else "EEF2FA"
        x = left_start
        for ci, cell in enumerate(row):
            add_rect(sld, x, y, col_widths[ci], row_h, bg, HEX_MGRAY, 0.5)
            add_text(sld, str(cell), x + 0.08, y + 0.06,
                     col_widths[ci] - 0.12, row_h - 0.08,
                     size=12, color_hex="1A1A2E", align=PP_ALIGN.LEFT)
            x += col_widths[ci]
    return sld


# ════════════════════════════════════════════════════════
#  01_기획서.pptx
# ════════════════════════════════════════════════════════

def build_proposal():
    prs = new_prs()

    # 표지
    title_slide(prs, "Family Photo Manager\n프로젝트 기획서",
                "가족 사진·동영상 통합 관리 시스템", "2026.03.29  |  v1.0")

    # 목차
    content_slide(prs, "목차", [
        {'text': '프로젝트 배경 및 목적', 'level': 0},
        {'text': '현황 분석', 'level': 0},
        {'text': '솔루션 방향', 'level': 0},
        {'text': '주요 기능 요약', 'level': 0},
        {'text': '클라우드 저장소 결정', 'level': 0},
        {'text': '기대 효과 및 제약 사항', 'level': 0},
        {'text': '개발 단계 계획', 'level': 0},
    ])

    # 배경 및 목적
    section_slide(prs, 1, "프로젝트 배경 및 목적")
    content_slide(prs, "배경 및 목적", [
        {'text': '배경', 'level': 0, 'bold': True},
        {'text': '가족 3인이 각자의 스마트폰으로 촬영한 사진·동영상이 분산 보관', 'level': 1},
        {'text': '중복 파일 다수 존재 → 불필요한 저장 공간 낭비', 'level': 1},
        {'text': '이벤트별 정리가 되어 있지 않아 원하는 사진 검색 어려움', 'level': 1},
        {'text': '---'},
        {'text': '목적', 'level': 0, 'bold': True},
        {'text': '하나의 클라우드 계정(Google Photos)에 중복 없이 통합 관리', 'level': 1},
        {'text': 'IT 비숙련자도 쉽게 사용할 수 있는 PWA 웹앱 제공', 'level': 1},
        {'text': '이벤트별 앨범 자동 생성으로 빠른 사진 검색 지원', 'level': 1},
    ])

    # 현황 분석
    section_slide(prs, 2, "현황 분석")
    table_slide(prs, "현황 분석",
        ['항목', '현황'],
        [
            ['가족 구성원', '3명 (iPhone 2대, Android 1대)'],
            ['총 데이터 용량', '약 50GB (사진 + 동영상)'],
            ['현재 보관 방식', '각자 기기 내 분산 보관'],
            ['중복 현황', '동일 행사 사진 다수 기기에 존재 (예상 20~40% 중복)'],
            ['IT 숙련도', '혼합 (비숙련자 포함)'],
            ['기존 클라우드', '네이버 마이박스 (30GB 무료 — 용량 부족)'],
        ],
        col_widths=[3.5, 9.0]
    )

    # 솔루션 방향
    section_slide(prs, 3, "솔루션 방향")
    content_slide(prs, "솔루션 방향 — PWA 웹앱 기반 통합 관리", [
        {'text': '선정 방식: C안 — 전용 웹앱 개발', 'level': 0},
        {'text': '앱 설치 불필요 — 브라우저에서 바로 실행 (PWA)', 'level': 1},
        {'text': 'iPhone/Android 모두 동일한 UI 제공', 'level': 1},
        {'text': '---'},
        {'text': '처리 흐름', 'level': 0, 'bold': True},
        {'text': '① 가족 각자가 PWA에서 사진 선택 및 업로드', 'level': 1},
        {'text': '② 서버에서 중복 파일 자동 감지 및 제거', 'level': 1},
        {'text': '③ 문서·스크린샷 감지 → 사람이 확인 후 처리', 'level': 1},
        {'text': '④ 이벤트명 태깅 후 Google Photos 앨범에 저장', 'level': 1},
        {'text': '---'},
        {'text': '향후 확장', 'level': 0, 'bold': True},
        {'text': '저장소 추상화 설계 → 추후 NAS로 무중단 이전 가능', 'level': 1},
    ])

    # 주요 기능
    section_slide(prs, 4, "주요 기능 요약")
    table_slide(prs, "주요 기능 요약",
        ['기능', '설명', '우선순위'],
        [
            ['파일 업로드', 'PWA에서 다중 선택 업로드, 진행률 표시', '필수'],
            ['중복 제거', 'MD5 해시 + 파일명 + 촬영시간 비교 자동 처리', '필수'],
            ['스크린샷 감지', 'EXIF 없음 / 파일명 패턴 감지 → 사용자 확인', '필수'],
            ['이벤트 태깅', '수동 입력 / 기존 이벤트 선택, 미분류는 날짜별 보관', '필수'],
            ['Google Photos 연동', 'API 업로드 + 앨범 자동 생성', '필수'],
            ['업로드 이력 관리', 'SQLite DB로 이력 저장, 재업로드 자동 Skip', '필수'],
            ['NAS 이전 도구', '폴더 구조 그대로 마이그레이션 (미래 단계)', '선택'],
        ],
        col_widths=[2.8, 6.7, 2.0]
    )

    # 클라우드 결정
    section_slide(prs, 5, "클라우드 저장소 결정")
    table_slide(prs, "클라우드 저장소 비교 및 결정",
        ['서비스', '무료 용량', '원본 화질', '50GB 가능', '선택'],
        [
            ['Google Photos', '압축 무제한', '❌ 압축', '✅ (압축)', '✅ 선택'],
            ['Amazon Photos', '사진 무제한+동영상 5GB', '✅', '△ 동영상 초과', ''],
            ['MEGA', '20GB', '✅', '❌', ''],
            ['네이버 마이박스', '30GB', '✅', '❌', ''],
        ],
        col_widths=[2.5, 3.2, 2.0, 2.3, 1.5]
    )

    # 기대효과 및 제약
    section_slide(prs, 6, "기대 효과 및 제약 사항")
    content_slide(prs, "기대 효과 및 제약 사항", [
        {'text': '기대 효과', 'level': 0, 'bold': True},
        {'text': '중복 파일 제거로 저장 공간 20~40% 절약', 'level': 1, 'color': '2774C0'},
        {'text': '이벤트별 앨범으로 원하는 사진 빠른 검색', 'level': 1, 'color': '2774C0'},
        {'text': '가족 전원이 하나의 앨범에 접근 가능', 'level': 1, 'color': '2774C0'},
        {'text': 'IT 비숙련자도 쉽게 사용 (앱 설치 불필요)', 'level': 1, 'color': '2774C0'},
        {'text': '---'},
        {'text': '제약 사항', 'level': 0, 'bold': True},
        {'text': '원본 화질 미보존: Google Photos 압축 저장 (사전 동의 필요)', 'level': 1, 'color': 'C0392B'},
        {'text': 'API 일일 한도: 초기 대량 업로드 시 속도 제한 고려', 'level': 1, 'color': 'C0392B'},
        {'text': 'Google 계정 필요: 공용 계정 1개 사전 생성 필요', 'level': 1, 'color': 'C0392B'},
    ],
    note="원본 화질 보존이 필요한 중요 파일은 별도 보관 권장")

    # 개발 단계
    section_slide(prs, 7, "개발 단계 계획")
    table_slide(prs, "개발 단계 계획",
        ['단계', '주요 내용', '비고'],
        [
            ['1단계 (핵심)', '업로드 + 중복 제거 + Google Photos 저장', '우선 구현'],
            ['2단계 (편의)', '문서/캡처 감지 + 검토 UI', '1단계 완료 후'],
            ['3단계 (정리)', '이벤트 태깅 + 앨범 관리 UI', '2단계 완료 후'],
            ['4단계 (선택)', 'NAS 이전 도구', '필요 시 구현'],
        ],
        col_widths=[2.5, 7.0, 2.5]
    )

    out = os.path.join(DOCS_DIR, '01_기획서.pptx')
    prs.save(out)
    print(f"  생성: {out}")


# ════════════════════════════════════════════════════════
#  02_요구사항정의서.xlsx
# ════════════════════════════════════════════════════════

def xl_header(ws, row, values, widths=None):
    fill = PatternFill("solid", fgColor=HEX_NAVY)
    font = Font(bold=True, color=HEX_WHITE, size=11)
    border = Border(
        left=Side(style='thin', color='AAAAAA'),
        right=Side(style='thin', color='AAAAAA'),
        top=Side(style='thin', color='AAAAAA'),
        bottom=Side(style='thin', color='AAAAAA'),
    )
    for ci, val in enumerate(values, 1):
        c = ws.cell(row=row, column=ci, value=val)
        c.fill = fill; c.font = font; c.border = border
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    if widths:
        for ci, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(ci)].width = w

def xl_row(ws, row, values, alt=False, priority=None):
    bg = "EEF2FA" if alt else HEX_WHITE
    if priority == '필수':   bg = "E8F5E9"
    elif priority == '권장': bg = "FFF8E1"
    elif priority == '제외': bg = "FFEBEE"
    fill   = PatternFill("solid", fgColor=bg)
    border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC'),
    )
    for ci, val in enumerate(values, 1):
        c = ws.cell(row=row, column=ci, value=val)
        c.fill = fill; c.border = border
        c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

def xl_section(ws, row, title):
    fill = PatternFill("solid", fgColor=HEX_BLUE)
    c = ws.cell(row=row, column=1, value=title)
    c.fill = fill
    c.font = Font(bold=True, color=HEX_WHITE, size=12)
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    ws.row_dimensions[row].height = 28

def build_requirements():
    wb = Workbook()
    ws = wb.active
    ws.title = "요구사항 목록"
    ws.freeze_panes = "A3"
    ws.sheet_view.showGridLines = True

    # 제목
    ws.merge_cells('A1:E1')
    c = ws['A1']
    c.value = "Family Photo Manager — 요구사항 정의서"
    c.font  = Font(bold=True, size=16, color=HEX_WHITE)
    c.fill  = PatternFill("solid", fgColor=HEX_NAVY)
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 40

    xl_header(ws, 2, ['요구사항 ID', '요구사항 내용', '비고', '우선순위', '개발 단계'],
              [14, 55, 20, 12, 12])
    ws.row_dimensions[2].height = 22

    data = [
        # (section_title, [(id, desc, note, priority, stage)])
        ("FR-01. 업로드", [
            ("FR-01-1", "사용자는 스마트폰 사진첩에서 사진/동영상을 다중 선택하여 업로드할 수 있다", "", "필수", "1단계"),
            ("FR-01-2", "업로드 진행률(%)을 실시간으로 표시한다", "", "필수", "1단계"),
            ("FR-01-3", "업로드 중단 후 이어올리기를 지원한다", "", "권장", "1단계"),
            ("FR-01-4", "iPhone Safari, Android Chrome 환경에서 정상 동작한다", "", "필수", "1단계"),
            ("FR-01-5", "PIN 번호 인증으로 가족 외 접근을 차단한다", "", "필수", "1단계"),
        ]),
        ("FR-02. 중복 제거", [
            ("FR-02-1", "MD5 해시가 동일한 파일은 완전 중복으로 판단하여 자동 제거한다", "", "필수", "1단계"),
            ("FR-02-2", "파일명과 EXIF 촬영시간이 모두 일치하는 파일은 중복으로 판단한다", "", "필수", "1단계"),
            ("FR-02-3", "동영상은 파일 크기 + 생성시간 비교로 중복 판단한다", "해시 연산 부담 고려", "필수", "1단계"),
            ("FR-02-4", "중복 제거된 파일 목록은 30일간 로그로 보관한다", "", "권장", "1단계"),
            ("FR-02-5", "중복 제거 전 사용자에게 요약 정보를 보여준다", "몇 개 제거 예정인지", "권장", "1단계"),
        ]),
        ("FR-03. 문서·스크린샷 처리", [
            ("FR-03-1", "EXIF 촬영 정보가 없는 파일을 스크린샷 후보로 감지한다", "", "필수", "2단계"),
            ("FR-03-2", "파일명이 Screenshot_, KakaoTalk_, 캡처_ 등 패턴에 해당하면 감지한다", "", "필수", "2단계"),
            ("FR-03-3", "감지된 파일은 자동 삭제하지 않고 사용자 확인 화면으로 이동한다", "", "필수", "2단계"),
            ("FR-03-4", "사용자는 썸네일을 확인하고 개별 또는 일괄로 삭제/보관을 선택한다", "", "필수", "2단계"),
            ("FR-03-5", "보관 선택 시 Google Photos의 별도 폴더(스크린샷)에 저장한다", "", "권장", "2단계"),
        ]),
        ("FR-04. 이벤트 분류", [
            ("FR-04-1", "사용자는 업로드 시 이벤트명을 직접 입력하거나 기존 이벤트에서 선택할 수 있다", "", "필수", "3단계"),
            ("FR-04-2", "이벤트를 지정하지 않은 파일은 날짜 기준(YYYY-MM) 미분류 폴더에 저장한다", "", "필수", "3단계"),
            ("FR-04-3", "이미 업로드된 파일의 이벤트를 사후에 변경할 수 있다", "", "권장", "3단계"),
            ("FR-04-4", "자동 이벤트 분류는 제공하지 않는다", "기준 모호로 제외", "제외", "—"),
        ]),
        ("FR-05. Google Photos 연동", [
            ("FR-05-1", "Google Photos API를 통해 파일을 업로드한다", "", "필수", "1단계"),
            ("FR-05-2", "이벤트명으로 Google Photos 앨범을 자동 생성한다", "", "필수", "1단계"),
            ("FR-05-3", "업로드 완료된 파일은 해당 앨범에 추가한다", "", "필수", "1단계"),
            ("FR-05-4", "업로드 이력을 SQLite DB에 저장하여 중복 업로드를 방지한다", "", "필수", "1단계"),
        ]),
        ("FR-06. 지속 관리", [
            ("FR-06-1", "이미 업로드된 파일을 재업로드 시 자동으로 Skip한다", "", "필수", "1단계"),
            ("FR-06-2", "업로드 이력 조회 화면을 제공한다", "", "권장", "3단계"),
        ]),
        ("NFR. 비기능 요구사항", [
            ("NFR-01", "사진 1장 업로드 처리 5초 이내 (네트워크 제외)", "성능", "필수", "전체"),
            ("NFR-02", "모바일 브라우저(iOS Safari, Android Chrome) 최적화", "접근성", "필수", "전체"),
            ("NFR-03", "PIN 인증, HTTPS 통신 필수", "보안", "필수", "1단계"),
            ("NFR-04", "향후 NAS 저장소로 교체 가능한 구조 (스토리지 레이어 추상화)", "확장성", "필수", "1단계"),
            ("NFR-05", "업로드 실패 시 자동 재시도 3회", "안정성", "필수", "1단계"),
        ]),
    ]

    r = 3
    alt = False
    for section_title, items in data:
        xl_section(ws, r, section_title)
        r += 1
        for item in items:
            xl_row(ws, r, list(item), alt=alt, priority=item[3])
            ws.row_dimensions[r].height = 28
            alt = not alt
            r += 1

    # 범례
    r += 1
    ws.cell(row=r, column=1, value="[우선순위 범례]").font = Font(bold=True, size=10)
    for label, bg in [('필수', 'E8F5E9'), ('권장', 'FFF8E1'), ('제외', 'FFEBEE')]:
        r += 1
        c = ws.cell(row=r, column=1, value=label)
        c.fill = PatternFill("solid", fgColor=bg)
        c.font = Font(size=10)
        c.alignment = Alignment(horizontal='center')

    out = os.path.join(DOCS_DIR, '02_요구사항정의서.xlsx')
    wb.save(out)
    print(f"  생성: {out}")


# ════════════════════════════════════════════════════════
#  03_시스템설계서.pptx
# ════════════════════════════════════════════════════════

def build_system_design():
    prs = new_prs()

    title_slide(prs, "Family Photo Manager\n시스템 설계서",
                "아키텍처 · 기술 스택 · DB · API 설계", "2026.03.29  |  v1.0")

    content_slide(prs, "목차", [
        {'text': '전체 아키텍처', 'level': 0},
        {'text': '기술 스택', 'level': 0},
        {'text': '처리 흐름 (중복 검사 / 스크린샷 감지)', 'level': 0},
        {'text': 'DB 설계', 'level': 0},
        {'text': 'API 엔드포인트', 'level': 0},
        {'text': 'Google Photos API 연동', 'level': 0},
        {'text': 'NAS 이전 대비 설계', 'level': 0},
    ])

    # 전체 아키텍처
    section_slide(prs, 1, "전체 아키텍처")
    content_slide(prs, "전체 아키텍처", [
        {'text': '가족 스마트폰 (iPhone × 2 / Android × 1)', 'level': 0, 'color': HEX_NAVY},
        {'text': 'HTTPS → PWA 웹앱 (브라우저 기반, PIN 인증)', 'level': 1},
        {'text': '---'},
        {'text': 'PWA → Backend Server (Python FastAPI)', 'level': 0, 'color': HEX_NAVY},
        {'text': '파일 수신 및 임시 저장', 'level': 1},
        {'text': '중복 검사 → 스크린샷 감지 → 이벤트 매핑', 'level': 1},
        {'text': 'Google Photos API 업로드 → SQLite 이력 기록', 'level': 1},
        {'text': '---'},
        {'text': 'Google Photos 앨범 구조', 'level': 0, 'color': HEX_NAVY},
        {'text': '2025_제주도여행  /  2025_크리스마스  /  미분류_2025-03  /  스크린샷', 'level': 1},
    ])

    # 기술 스택
    section_slide(prs, 2, "기술 스택")
    table_slide(prs, "기술 스택",
        ['레이어', '기술', '선택 이유'],
        [
            ['Frontend', 'HTML5 + Vanilla JS (PWA)', '앱 설치 불필요, iOS/Android 호환'],
            ['Backend', 'Python 3.11 + FastAPI', 'EXIF 라이브러리 풍부, 비동기 처리'],
            ['중복 검사', 'hashlib (MD5) + piexif', '정확한 해시 비교, EXIF 분석'],
            ['Google 연동', 'google-auth + requests', 'Google Photos REST API'],
            ['DB', 'SQLite', '가벼운 이력 관리, 별도 서버 불필요'],
            ['호스팅', '로컬 Mac (개발) → Railway/Fly.io (배포)', '가족 내부 사용에 적합'],
        ],
        col_widths=[2.2, 3.8, 6.0]
    )

    # 처리 흐름
    section_slide(prs, 3, "처리 흐름")
    content_slide(prs, "중복 검사 처리 흐름", [
        {'text': '[1단계] MD5 해시 계산', 'level': 0, 'color': HEX_BLUE},
        {'text': 'DB에 동일 해시 존재 → 중복 → Skip (로그 기록)', 'level': 1},
        {'text': '---'},
        {'text': '[2단계] 파일명 + EXIF 촬영시간 비교', 'level': 0, 'color': HEX_BLUE},
        {'text': '둘 다 일치 → 중복 → Skip (로그 기록)', 'level': 1},
        {'text': '---'},
        {'text': '[3단계] 동영상 처리', 'level': 0, 'color': HEX_BLUE},
        {'text': '파일 크기 + 파일 생성시간 비교 (해시 연산 부담 고려)', 'level': 1},
        {'text': '---'},
        {'text': '모든 단계 통과 → 신규 파일 → 다음 단계 진행', 'level': 0, 'color': '4CAF50', 'bold': True},
    ])

    content_slide(prs, "스크린샷 감지 흐름", [
        {'text': '감지 조건', 'level': 0, 'bold': True},
        {'text': 'EXIF에 DateTimeOriginal 없음', 'level': 1},
        {'text': '파일명 패턴 매칭: Screenshot_, KakaoTalk_, 카카오톡_, 캡처_, Capture_', 'level': 1},
        {'text': '---'},
        {'text': '감지 시 처리', 'level': 0, 'bold': True},
        {'text': '① pending_reviews 테이블에 저장', 'level': 1},
        {'text': '② 임시 폴더에 파일 보관', 'level': 1},
        {'text': '③ 사용자에게 검토 알림 표시', 'level': 1},
        {'text': '④ 사용자가 썸네일 확인 후 삭제 / 보관 선택', 'level': 1},
    ], note="감지된 파일은 사용자 확인 없이 절대 자동 삭제하지 않음")

    # DB 설계
    section_slide(prs, 4, "DB 설계")
    table_slide(prs, "DB 테이블: uploaded_files (업로드 이력)",
        ['컬럼명', '타입', '설명'],
        [
            ['id', 'INTEGER PK', '자동 증가'],
            ['md5_hash', 'TEXT', '파일 MD5 해시'],
            ['filename', 'TEXT', '원본 파일명'],
            ['taken_at', 'TEXT', 'EXIF 촬영시간 (ISO8601)'],
            ['file_size', 'INTEGER', '파일 크기 (bytes)'],
            ['media_type', 'TEXT', 'photo / video'],
            ['event_name', 'TEXT', '이벤트명 (없으면 NULL)'],
            ['google_media_id', 'TEXT', 'Google Photos 미디어 ID'],
            ['uploaded_by', 'TEXT', '업로더 이름'],
            ['status', 'TEXT', 'uploaded / skipped / pending_review'],
        ],
        col_widths=[3.0, 2.5, 6.5]
    )

    # API
    section_slide(prs, 5, "API 엔드포인트")
    table_slide(prs, "Backend REST API 엔드포인트",
        ['Method', 'Path', '설명'],
        [
            ['POST', '/api/upload', '파일 업로드 + 중복 검사 시작'],
            ['GET', '/api/pending', '검토 대기 파일 목록 조회'],
            ['POST', '/api/pending/{id}/resolve', '검토 결과 처리 (keep / delete)'],
            ['GET', '/api/events', '이벤트 목록 조회'],
            ['POST', '/api/events', '이벤트 생성'],
            ['GET', '/api/history', '업로드 이력 조회'],
            ['GET', '/api/stats', '통계 (총 업로드, 중복 제거, 용량 등)'],
        ],
        col_widths=[1.8, 4.0, 6.2]
    )

    # NAS 이전
    section_slide(prs, 6, "NAS 이전 대비 설계")
    content_slide(prs, "NAS 이전 대비 — 스토리지 레이어 추상화", [
        {'text': '설계 원칙', 'level': 0, 'bold': True},
        {'text': 'StorageBase 추상 클래스로 스토리지 인터페이스 정의', 'level': 1},
        {'text': 'GooglePhotosStorage / NASStorage 각각 구현', 'level': 1},
        {'text': '백엔드 코드 최소 변경으로 저장소 교체 가능', 'level': 1},
        {'text': '---'},
        {'text': '이전 시 작업 범위', 'level': 0, 'bold': True},
        {'text': 'NASStorage 클래스 구현 (1회)', 'level': 1},
        {'text': '설정 파일에서 STORAGE=nas 로 변경', 'level': 1},
        {'text': '기존 Google Photos 데이터 → NAS 폴더 구조 그대로 복사', 'level': 1},
        {'text': 'SQLite DB는 그대로 유지 (이력 보존)', 'level': 1},
    ], note="폴더 구조: /가족사진/2025_제주도여행/, /가족사진/미분류_2025-03/ 등")

    out = os.path.join(DOCS_DIR, '03_시스템설계서.pptx')
    prs.save(out)
    print(f"  생성: {out}")


# ════════════════════════════════════════════════════════
#  04_WBS.xlsx
# ════════════════════════════════════════════════════════

def build_wbs():
    wb = Workbook()
    ws = wb.active
    ws.title = "WBS"
    ws.freeze_panes = "A4"

    # 제목
    ws.merge_cells('A1:J1')
    c = ws['A1']
    c.value = "Family Photo Manager — WBS (Work Breakdown Structure)"
    c.font  = Font(bold=True, size=15, color=HEX_WHITE)
    c.fill  = PatternFill("solid", fgColor=HEX_NAVY)
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 38

    # 부제
    ws.merge_cells('A2:J2')
    ws['A2'].value = "작성일: 2026-03-29  |  총 4단계"
    ws['A2'].font  = Font(size=10, color="666666")
    ws['A2'].alignment = Alignment(horizontal='right', vertical='center')
    ws.row_dimensions[2].height = 18

    headers = ['단계', '작업 ID', '작업명', '담당', '예상 기간', '선행 작업', '상태', '비고']
    widths  = [8, 10, 38, 12, 12, 12, 12, 22]
    xl_header(ws, 3, headers, widths)
    ws.row_dimensions[3].height = 24

    tasks = [
        # (phase, id, name, owner, duration, depends, status, note, is_section)
        ("1단계 — 핵심 기능", None, None, None, None, None, None, None, True),
        ("1단계", "1-1", "개발환경 구성 및 프로젝트 초기화", "개발자", "1일", "-", "대기", "Python, FastAPI 세팅", False),
        ("1단계", "1-2", "Google Photos OAuth 인증 구현", "개발자", "2일", "1-1", "대기", "공용 계정 생성 필요", False),
        ("1단계", "1-3", "파일 업로드 백엔드 API 구현", "개발자", "2일", "1-1", "대기", "임시 저장, 청크 업로드", False),
        ("1단계", "1-4", "중복 검사 로직 구현", "개발자", "2일", "1-3", "대기", "MD5 + EXIF + 파일명", False),
        ("1단계", "1-5", "Google Photos API 업로드 연동", "개발자", "2일", "1-2, 1-3", "대기", "앨범 생성 포함", False),
        ("1단계", "1-6", "SQLite 이력 DB 구현", "개발자", "1일", "1-5", "대기", "", False),
        ("1단계", "1-7", "PWA 업로드 UI 구현", "개발자", "3일", "1-3", "대기", "모바일 최적화", False),
        ("1단계", "1-8", "PIN 인증 구현", "개발자", "1일", "1-7", "대기", "", False),
        ("1단계", "1-9", "1단계 통합 테스트", "개발자", "2일", "1-6, 1-7, 1-8", "대기", "실제 폰으로 업로드 테스트", False),
        ("2단계 — 문서·캡처 처리", None, None, None, None, None, None, None, True),
        ("2단계", "2-1", "EXIF 분석 및 스크린샷 감지 로직 구현", "개발자", "2일", "1-9", "대기", "", False),
        ("2단계", "2-2", "파일명 패턴 매칭 구현", "개발자", "1일", "2-1", "대기", "Screenshot_, KakaoTalk_ 등", False),
        ("2단계", "2-3", "검토 대기 UI 구현 (썸네일 + 선택)", "개발자", "2일", "2-1", "대기", "개별/일괄 처리", False),
        ("2단계", "2-4", "2단계 통합 테스트", "개발자", "1일", "2-3", "대기", "", False),
        ("3단계 — 이벤트 관리", None, None, None, None, None, None, None, True),
        ("3단계", "3-1", "이벤트 태깅 UI 구현", "개발자", "2일", "2-4", "대기", "업로드 시 선택/입력", False),
        ("3단계", "3-2", "이벤트 앨범 관리 화면 구현", "개발자", "2일", "3-1", "대기", "", False),
        ("3단계", "3-3", "업로드 이력 조회 화면 구현", "개발자", "1일", "3-1", "대기", "", False),
        ("3단계", "3-4", "3단계 통합 테스트 + 가족 사용성 테스트", "전원", "2일", "3-2, 3-3", "대기", "비숙련자 테스트 포함", False),
        ("4단계 — NAS 이전 (선택)", None, None, None, None, None, None, None, True),
        ("4단계", "4-1", "NASStorage 클래스 구현", "개발자", "2일", "3-4", "대기", "필요 시 구현", False),
        ("4단계", "4-2", "Google Photos → NAS 마이그레이션 스크립트", "개발자", "2일", "4-1", "대기", "", False),
        ("4단계", "4-3", "NAS 이전 테스트", "개발자", "1일", "4-2", "대기", "", False),
    ]

    r = 4
    alt = False
    for t in tasks:
        if t[8]:  # section row
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
            c = ws.cell(row=r, column=1, value=t[0])
            c.fill  = PatternFill("solid", fgColor="2774C0")
            c.font  = Font(bold=True, color=HEX_WHITE, size=11)
            c.alignment = Alignment(horizontal='left', vertical='center')
            ws.row_dimensions[r].height = 26
            r += 1
            alt = False
            continue

        bg   = "EEF2FA" if alt else HEX_WHITE
        fill = PatternFill("solid", fgColor=bg)
        border = Border(
            left=Side(style='thin', color='CCCCCC'),
            right=Side(style='thin', color='CCCCCC'),
            top=Side(style='thin', color='CCCCCC'),
            bottom=Side(style='thin', color='CCCCCC'),
        )
        values = [t[0], t[1], t[2], t[3], t[4], t[5], t[6], t[7]]
        for ci, val in enumerate(values, 1):
            c = ws.cell(row=r, column=ci, value=val)
            c.fill = fill; c.border = border
            c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            if ci == 7:  # 상태 컬럼
                status_colors = {'완료': 'C8E6C9', '진행중': 'FFF9C4', '대기': 'F5F5F5'}
                c.fill = PatternFill("solid", fgColor=status_colors.get(val, 'F5F5F5'))
        ws.row_dimensions[r].height = 22
        alt = not alt
        r += 1

    out = os.path.join(DOCS_DIR, '04_WBS.xlsx')
    wb.save(out)
    print(f"  생성: {out}")


# ════════════════════════════════════════════════════════
#  실행
# ════════════════════════════════════════════════════════

if __name__ == '__main__':
    print("문서 생성 중...")
    build_proposal()
    build_requirements()
    build_system_design()
    build_wbs()
    print("\n완료! docs/ 폴더를 확인하세요.")
