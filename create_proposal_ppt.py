"""
일본 니신 식용유 병 AI+NIR 인식•분쇄•탈유•회수 일체형 장치 개발 제안서
PowerPoint 자동 생성 스크립트

사용법:
    pip install -r requirements.txt
    python create_proposal_ppt.py
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ── 색상 팔레트 ──────────────────────────────────────────────
DARK_BLUE   = RGBColor(0x00, 0x33, 0x66)   # #003366
MID_BLUE    = RGBColor(0x00, 0x5B, 0xA4)   # #005BA4
LIGHT_BLUE  = RGBColor(0xD6, 0xE8, 0xFF)   # #D6E8FF
ACCENT      = RGBColor(0x00, 0xA8, 0xE8)   # #00A8E8
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
DARK_GRAY   = RGBColor(0x33, 0x33, 0x33)
LIGHT_GRAY  = RGBColor(0xF2, 0xF2, 0xF2)
GREEN       = RGBColor(0x00, 0x7A, 0x33)   # #007A33

# ── 파일 경로 ────────────────────────────────────────────────
SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
IMAGE_PATH  = os.path.join(SCRIPT_DIR, "2026-03-17 17;52;03.JPG")
OUTPUT_PATH = os.path.join(SCRIPT_DIR, "일본_니신_식용유_병_AI_NIR_제안서.pptx")

# ── 슬라이드 크기 (와이드스크린 16:9) ────────────────────────
SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)
PROPOSAL_DATE = "2026년 3월"


# ────────────────────────────────────────────────────────────
# 헬퍼 함수
# ────────────────────────────────────────────────────────────

def set_slide_bg(slide, color: RGBColor):
    """슬라이드 배경색을 단색으로 설정합니다."""
    from pptx.oxml.ns import qn
    from lxml import etree

    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, left, top, width, height, fill_color=None, line_color=None, line_width=None):
    """사각형 도형을 추가하고 반환합니다."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, width, height,
    )
    shape.line.fill.background()  # 기본 선 없애기
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        if line_width:
            shape.line.width = line_width
    else:
        shape.line.fill.background()
    return shape


def add_textbox(slide, text, left, top, width, height,
                font_size=18, bold=False, color=WHITE,
                align=PP_ALIGN.LEFT, font_name="맑은 고딕",
                wrap=True, auto_fit=False):
    """텍스트 박스를 추가하고 반환합니다."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font_name
    return txBox


def add_title_bar(slide, title_text, subtitle_text=None):
    """슬라이드 상단에 진한 파란색 제목 바를 추가합니다."""
    bar = add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(1.2), fill_color=DARK_BLUE)
    add_textbox(slide, title_text,
                Inches(0.3), Inches(0.15), Inches(12.5), Inches(0.7),
                font_size=24, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    if subtitle_text:
        add_textbox(slide, subtitle_text,
                    Inches(0.3), Inches(0.8), Inches(12.5), Inches(0.35),
                    font_size=14, bold=False, color=ACCENT, align=PP_ALIGN.LEFT)


def add_content_area(slide, lines, left, top, width, height,
                     font_size=16, color=DARK_GRAY, line_spacing=1.3):
    """멀티라인 텍스트 박스를 추가합니다."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    first = True
    for line in lines:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = line
        run.font.size = Pt(font_size)
        run.font.color.rgb = color
        run.font.name = "맑은 고딕"
        p.space_after = Pt(4)
    return txBox


def add_badge(slide, text, left, top, width=Inches(2.5), height=Inches(0.4),
              fill=MID_BLUE, font_size=13):
    """키워드 배지 도형을 추가합니다."""
    shape = add_rect(slide, left, top, width, height, fill_color=fill)
    tf = shape.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = True
    run.font.color.rgb = WHITE
    run.font.name = "맑은 고딕"
    return shape


def add_flow_arrow(slide, left, top, width=Inches(0.4), height=Inches(0.5)):
    """→ 화살표 텍스트를 추가합니다."""
    add_textbox(slide, "→", left, top, width, height,
                font_size=20, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)


def add_numbered_content(slide, items, left, top, width, height,
                         font_size=15, number_color=ACCENT, text_color=DARK_GRAY):
    """번호 있는 항목 목록을 추가합니다."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    first = True
    for i, (num, text) in enumerate(items):
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        run_num = p.add_run()
        run_num.text = f"{num}  "
        run_num.font.size = Pt(font_size)
        run_num.font.bold = True
        run_num.font.color.rgb = number_color
        run_num.font.name = "맑은 고딕"
        run_text = p.add_run()
        run_text.text = text
        run_text.font.size = Pt(font_size)
        run_text.font.color.rgb = text_color
        run_text.font.name = "맑은 고딕"
        p.space_after = Pt(6)
    return txBox


# ────────────────────────────────────────────────────────────
# 슬라이드 생성 함수
# ────────────────────────────────────────────────────────────

def slide_01_cover(prs):
    """슬라이드 1: 표지"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_slide_bg(slide, DARK_BLUE)

    # 상단 장식 바
    add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.15), fill_color=ACCENT)

    # 하단 장식 바
    add_rect(slide, Inches(0), Inches(7.35), SLIDE_W, Inches(0.15), fill_color=ACCENT)

    # 이미지 (있는 경우)
    image_inserted = False
    if os.path.exists(IMAGE_PATH):
        try:
            slide.shapes.add_picture(
                IMAGE_PATH,
                Inches(8.8), Inches(1.5),
                Inches(4.0), Inches(3.5),
            )
            image_inserted = True
        except Exception:
            pass

    # 메인 제목
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(8.0), Inches(2.2))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = "일본 니신 식용유 병"
    run.font.size = Pt(32)
    run.font.bold = True
    run.font.color.rgb = WHITE
    run.font.name = "맑은 고딕"

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    run2 = p2.add_run()
    run2.text = "AI+NIR 인식•분쇄•탈유•회수"
    run2.font.size = Pt(32)
    run2.font.bold = True
    run2.font.color.rgb = ACCENT
    run2.font.name = "맑은 고딕"

    p3 = tf.add_paragraph()
    p3.alignment = PP_ALIGN.LEFT
    run3 = p3.add_run()
    run3.text = "일체형 장치 개발 제안서"
    run3.font.size = Pt(32)
    run3.font.bold = True
    run3.font.color.rgb = WHITE
    run3.font.name = "맑은 고딕"

    # 구분선
    add_rect(slide, Inches(0.5), Inches(3.8), Inches(7.5), Inches(0.04), fill_color=ACCENT)

    # 부제
    add_textbox(slide,
                "AI 기반 식용유 병 자동 인식 및 자원순환 일체형 시스템",
                Inches(0.5), Inches(4.0), Inches(8.0), Inches(0.6),
                font_size=17, bold=False, color=LIGHT_BLUE, align=PP_ALIGN.LEFT)

    # 제안 일자
    add_textbox(slide, f"제안 일자: {PROPOSAL_DATE}",
                Inches(0.5), Inches(4.8), Inches(5.0), Inches(0.5),
                font_size=15, bold=False, color=LIGHT_BLUE, align=PP_ALIGN.LEFT)

    # 키워드 배지
    badge_data = [
        ("AI Vision", Inches(0.5)),
        ("NIR Spectroscopy", Inches(3.3)),
        ("자원순환", Inches(6.3)),
        ("ESG", Inches(8.8)),
    ]
    for label, lft in badge_data:
        add_badge(slide, label, lft, Inches(6.5), width=Inches(2.5), height=Inches(0.45))

    if not image_inserted:
        # 이미지 없을 때 대체 블록
        add_rect(slide, Inches(8.8), Inches(1.5), Inches(4.0), Inches(3.5),
                 fill_color=MID_BLUE, line_color=ACCENT, line_width=Pt(1))
        add_textbox(slide, "[ 니신 식용유 병\n  이미지 ]",
                    Inches(8.8), Inches(2.5), Inches(4.0), Inches(1.5),
                    font_size=16, bold=False, color=LIGHT_BLUE, align=PP_ALIGN.CENTER)


def slide_02_toc(prs):
    """슬라이드 2: 목차"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "목 차")

    toc_left = [
        ("01", "사업 개요"),
        ("02", "기술 배경 및 필요성"),
        ("03", "핵심 기술 (AI 비전 인식)"),
        ("04", "핵심 기술 (NIR 근적외선 분광)"),
        ("05", "시스템 구성도"),
        ("06", "공정 프로세스 흐름"),
        ("07", "분쇄 시스템"),
    ]
    toc_right = [
        ("08", "탈유 시스템"),
        ("09", "회수 및 재자원화"),
        ("10", "기대 효과"),
        ("11", "추진 일정"),
        ("12", "예산 계획"),
        ("13", "결론"),
    ]

    for col_idx, items in enumerate([toc_left, toc_right]):
        col_left = Inches(0.5 + col_idx * 6.5)
        for row_idx, (num, title) in enumerate(items):
            top = Inches(1.4 + row_idx * 0.75)
            add_rect(slide, col_left, top, Inches(0.55), Inches(0.55),
                     fill_color=DARK_BLUE)
            add_textbox(slide, num,
                        col_left, top, Inches(0.55), Inches(0.55),
                        font_size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
            add_textbox(slide, title,
                        col_left + Inches(0.65), top + Inches(0.05),
                        Inches(5.5), Inches(0.5),
                        font_size=15, bold=False, color=DARK_GRAY, align=PP_ALIGN.LEFT)
            # 구분 밑줄
            add_rect(slide, col_left, top + Inches(0.58),
                     Inches(6.0), Inches(0.03), fill_color=LIGHT_BLUE)


def slide_03_overview(prs):
    """슬라이드 3: 사업 개요"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "사업 개요", "Project Overview")

    info = [
        ("프로젝트명",  "일본 니신 식용유 병 AI+NIR 인식•분쇄•탈유•회수 일체형 장치 개발"),
        ("대  상",      "일본 니신(Nisshin Oillio) 식용유 PET 병"),
        ("목  적",      "사용 후 식용유 병의 AI 기반 자동 분류, NIR 재질 판별,\n"
                        "분쇄·탈유·자원 회수 프로세스를 단일 장치로 통합"),
    ]

    top_start = Inches(1.4)
    for i, (label, value) in enumerate(info):
        top = top_start + Inches(i * 1.35)
        add_rect(slide, Inches(0.4), top, Inches(2.2), Inches(0.5), fill_color=DARK_BLUE)
        add_textbox(slide, label,
                    Inches(0.4), top, Inches(2.2), Inches(0.5),
                    font_size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, value,
                    Inches(2.8), top, Inches(10.0), Inches(0.9),
                    font_size=15, bold=False, color=DARK_GRAY, align=PP_ALIGN.LEFT)
        add_rect(slide, Inches(0.4), top + Inches(0.52),
                 Inches(12.5), Inches(0.03), fill_color=LIGHT_BLUE)

    # 핵심 키워드
    add_textbox(slide, "핵심 키워드",
                Inches(0.4), Inches(5.5), Inches(2.5), Inches(0.5),
                font_size=15, bold=True, color=DARK_BLUE, align=PP_ALIGN.LEFT)
    keywords = ["AI Vision", "NIR Spectroscopy", "자원순환", "ESG", "PET 재활용"]
    for k, kw in enumerate(keywords):
        add_badge(slide, kw, Inches(0.4 + k * 2.55), Inches(6.0),
                  width=Inches(2.3), height=Inches(0.5))


def slide_04_background(prs):
    """슬라이드 4: 기술 배경 및 필요성"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "기술 배경 및 필요성", "Technology Background & Necessity")

    sections = [
        ("일본 식용유 시장 현황",
         ["• 연간 약 250만 톤 식용유 소비 (일본 전국)", "• 니신 오일리오(Nisshin Oillio) 시장 점유율 1위",
          "• 연간 수억 개의 PET 식용유 병 유통"]),
        ("재활용의 어려움",
         ["• 잔여 식용유로 인한 재활용 공정 오염", "• 라벨·뚜껑 이물질 혼입",
          "• 재질 혼합(PET/PP/HDPE) 문제"]),
        ("기존 수작업의 한계",
         ["• 수작업 분류: 처리 속도 및 정확도 한계", "• 인건비 상승 및 작업 환경 위험",
          "• 분류 오류로 인한 재활용 품질 저하"]),
        ("AI+NIR 자동화 필요성",
         ["• 99% 이상 인식 정확도 달성 가능", "• 연속 자동화 공정으로 처리량 극대화",
          "• ESG 경영 및 탄소중립 목표 부합"]),
    ]

    for i, (title, bullets) in enumerate(sections):
        col = i % 2
        row = i // 2
        left = Inches(0.4 + col * 6.5)
        top  = Inches(1.4 + row * 2.7)
        w    = Inches(6.1)
        h    = Inches(2.5)

        add_rect(slide, left, top, w, h,
                 fill_color=LIGHT_GRAY, line_color=MID_BLUE, line_width=Pt(1))
        add_rect(slide, left, top, w, Inches(0.45), fill_color=MID_BLUE)
        add_textbox(slide, title,
                    left + Inches(0.1), top, w - Inches(0.2), Inches(0.45),
                    font_size=14, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
        add_content_area(slide, bullets,
                         left + Inches(0.15), top + Inches(0.5),
                         w - Inches(0.3), h - Inches(0.6),
                         font_size=13, color=DARK_GRAY)


def slide_05_ai_vision(prs):
    """슬라이드 5: 핵심 기술 - AI 비전 인식"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "핵심 기술 ① — AI 비전 인식", "Deep Learning Based Vision Recognition")

    items = [
        ("딥러닝 모델",       "CNN / YOLO 기반 실시간 이미지 인식 모델 적용"),
        ("인식 대상",         "식용유 병 형태, 라벨, 브랜드, 색상 자동 인식"),
        ("이물질 구분",       "타 포장재 및 이물질 자동 구분·배제"),
        ("인식률 목표",       "99% 이상 (현장 조명·각도 변화 대응)"),
        ("처리 속도",         "초당 30프레임 이상 실시간 분석"),
        ("학습 데이터",       "니신 오일리오 전 제품 라인업 이미지 학습"),
    ]

    for i, (label, desc) in enumerate(items):
        top = Inches(1.4 + i * 0.9)
        add_rect(slide, Inches(0.4), top + Inches(0.1), Inches(0.06), Inches(0.55),
                 fill_color=ACCENT)
        add_rect(slide, Inches(0.6), top, Inches(2.8), Inches(0.65), fill_color=LIGHT_BLUE)
        add_textbox(slide, label,
                    Inches(0.65), top, Inches(2.7), Inches(0.65),
                    font_size=14, bold=True, color=DARK_BLUE, align=PP_ALIGN.LEFT)
        add_textbox(slide, desc,
                    Inches(3.6), top, Inches(9.3), Inches(0.65),
                    font_size=14, bold=False, color=DARK_GRAY, align=PP_ALIGN.LEFT)

    # 사이드 박스
    add_rect(slide, Inches(9.8), Inches(1.4), Inches(3.2), Inches(5.5),
             fill_color=DARK_BLUE, line_color=ACCENT, line_width=Pt(1))
    side_lines = [
        "[ AI 비전 인식 개념도 ]",
        "",
        "카메라 모듈",
        "  ↓",
        "전처리 (노이즈 제거)",
        "  ↓",
        "YOLO/CNN 추론",
        "  ↓",
        "분류 신호 출력",
        "  ↓",
        "자동 분류 액추에이터",
    ]
    add_content_area(slide, side_lines,
                     Inches(9.9), Inches(1.5), Inches(3.0), Inches(5.3),
                     font_size=13, color=WHITE)


def slide_06_nir(prs):
    """슬라이드 6: 핵심 기술 - NIR 근적외선 분광"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "핵심 기술 ② — NIR 근적외선 분광", "Near Infrared Spectroscopy")

    items = [
        ("NIR 파장대",    "800 ~ 2500 nm 근적외선 활용"),
        ("재질 판별",     "PET, PP, HDPE, PS 등 플라스틱 종류 자동 판별"),
        ("분석 속도",     "1개 병당 분석 시간 0.1초 이내"),
        ("실시간 출력",   "분류 신호 컨트롤러로 즉시 전송"),
        ("혼합 재질",     "혼합 플라스틱 자동 검출 및 분리 신호 생성"),
        ("정확도",        "재질 판별 정확도 99.5% 이상 목표"),
    ]

    for i, (label, desc) in enumerate(items):
        top = Inches(1.4 + i * 0.9)
        add_rect(slide, Inches(0.4), top + Inches(0.1), Inches(0.06), Inches(0.55),
                 fill_color=GREEN)
        add_rect(slide, Inches(0.6), top, Inches(2.8), Inches(0.65), fill_color=LIGHT_BLUE)
        add_textbox(slide, label,
                    Inches(0.65), top, Inches(2.7), Inches(0.65),
                    font_size=14, bold=True, color=DARK_BLUE, align=PP_ALIGN.LEFT)
        add_textbox(slide, desc,
                    Inches(3.6), top, Inches(9.3), Inches(0.65),
                    font_size=14, bold=False, color=DARK_GRAY, align=PP_ALIGN.LEFT)

    # 파장 시각화 (텍스트 기반)
    add_rect(slide, Inches(9.8), Inches(1.4), Inches(3.2), Inches(5.5),
             fill_color=DARK_BLUE)
    nir_lines = [
        "[ NIR 스펙트럼 분석 ]",
        "",
        "800nm ─── PET",
        "1000nm ─── PP",
        "1200nm ─── HDPE",
        "1600nm ─── PS",
        "2000nm ─── 혼합재질",
        "2500nm ─── 기타",
        "",
        "▶ 재질별 고유 흡수 피크",
        "  분석으로 자동 판별",
    ]
    add_content_area(slide, nir_lines,
                     Inches(9.9), Inches(1.5), Inches(3.0), Inches(5.3),
                     font_size=13, color=WHITE)


def slide_07_system_diagram(prs):
    """슬라이드 7: 시스템 구성도"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "시스템 구성도", "System Block Diagram")

    steps = [
        ("투입",      "회수된\n식용유 병"),
        ("AI 비전\n인식", "형태·라벨\n자동 인식"),
        ("NIR\n재질 판별", "소재별\n자동 분류"),
        ("자동\n분류",  "비대상\n제외"),
        ("분쇄",      "파쇄/분쇄\n처리"),
        ("탈유",      "잔여유\n분리"),
        ("재자원화",  "소재별\n분리출하"),
        ("출하",      "재생원료\n출하"),
    ]

    n = len(steps)
    box_w = Inches(1.35)
    box_h = Inches(1.5)
    gap   = Inches(0.05)
    total_w = n * box_w + (n - 1) * Inches(0.35)
    start_x = (SLIDE_W - total_w) / 2
    top = Inches(2.2)

    for i, (title, desc) in enumerate(steps):
        left = start_x + i * (box_w + Inches(0.35))
        fill = DARK_BLUE if i % 2 == 0 else MID_BLUE
        add_rect(slide, left, top, box_w, box_h, fill_color=fill)
        add_textbox(slide, title,
                    left, top + Inches(0.1), box_w, Inches(0.65),
                    font_size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, desc,
                    left, top + Inches(0.75), box_w, Inches(0.7),
                    font_size=11, bold=False, color=LIGHT_BLUE, align=PP_ALIGN.CENTER)
        if i < n - 1:
            arrow_left = left + box_w
            add_textbox(slide, "→",
                        arrow_left, top + Inches(0.5), Inches(0.35), Inches(0.5),
                        font_size=18, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)

    # 하단 설명
    desc_items = [
        "• AI 비전 인식 카메라: 고해상도 라인스캔 카메라 (4K, 30fps)",
        "• NIR 센서: 인라인 근적외선 분광기 (800~2500nm)",
        "• 분쇄기: 고속 회전식 분쇄기 (500kg/h)",
        "• 탈유 장치: 원심분리 + 열풍 건조 복합 방식",
        "• 중앙 제어 시스템: PLC + AI 서버 통합 제어",
    ]
    add_content_area(slide, desc_items,
                     Inches(0.4), Inches(4.1), Inches(12.5), Inches(3.0),
                     font_size=13, color=DARK_GRAY)


def slide_08_process(prs):
    """슬라이드 8: 공정 프로세스 흐름"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "공정 프로세스 흐름", "Process Flow")

    processes = [
        ("① 투입",        "회수된 식용유 병을 컨베이어 라인에 투입. 이물질 사전 제거 후 정렬 공급."),
        ("② AI 비전 인식", "고해상도 카메라로 식용유 병 자동 인식. YOLO 모델로 형태·라벨·브랜드 분류."),
        ("③ NIR 판별",     "근적외선 분광기로 병 소재(PET/PP/HDPE) 감별. 0.1초 이내 실시간 판정."),
        ("④ 분쇄",         "인식·선별된 병을 고속 분쇄기로 자동 파쇄. 분쇄 입도 10mm 이하."),
        ("⑤ 탈유",         "분쇄물에서 잔여 식용유를 원심분리+열풍 건조로 분리·회수. 탈유율 95% 이상."),
        ("⑥ 재자원화",     "식용유(바이오디젤 원료), 플라스틱 파쇄물(재생 펠릿), 기타물질 분리·출하."),
    ]

    for i, (step, desc) in enumerate(processes):
        col = i % 2
        row = i // 2
        left = Inches(0.4 + col * 6.5)
        top  = Inches(1.4 + row * 1.9)
        w    = Inches(6.1)
        h    = Inches(1.75)

        add_rect(slide, left, top, w, h,
                 fill_color=LIGHT_GRAY, line_color=MID_BLUE, line_width=Pt(1))
        add_rect(slide, left, top, Inches(0.08), h, fill_color=ACCENT)
        add_textbox(slide, step,
                    left + Inches(0.15), top + Inches(0.1), w - Inches(0.2), Inches(0.5),
                    font_size=14, bold=True, color=DARK_BLUE, align=PP_ALIGN.LEFT)
        add_textbox(slide, desc,
                    left + Inches(0.15), top + Inches(0.65), w - Inches(0.3), Inches(1.0),
                    font_size=13, bold=False, color=DARK_GRAY, align=PP_ALIGN.LEFT)


def slide_09_crusher(prs):
    """슬라이드 9: 분쇄 시스템 상세"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "분쇄 시스템 상세", "Crushing System Details")

    specs = [
        ("방식",       "고속 회전 분쇄기 (로터리 블레이드 방식)"),
        ("처리 용량",  "500 kg/h 이상"),
        ("분쇄 입도",  "10 mm 이하 균일 파쇄"),
        ("회전 속도",  "1,500 ~ 3,000 RPM 가변 제어"),
        ("구동 전력",  "37 kW 모터 구동"),
        ("소음 수준",  "85 dB(A) 이하 (방음 캡슐 설계)"),
        ("냉각 방식",  "수냉식 자동 온도 제어"),
        ("안전 장치",  "과부하 보호 회로, 비상 정지 버튼"),
    ]

    for i, (label, value) in enumerate(specs):
        top  = Inches(1.4 + i * 0.7)
        fill = DARK_BLUE if i % 2 == 0 else MID_BLUE
        add_rect(slide, Inches(0.4), top, Inches(2.6), Inches(0.6), fill_color=fill)
        add_textbox(slide, label,
                    Inches(0.5), top, Inches(2.4), Inches(0.6),
                    font_size=13, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
        add_textbox(slide, value,
                    Inches(3.2), top, Inches(9.8), Inches(0.6),
                    font_size=13, bold=False, color=DARK_GRAY, align=PP_ALIGN.LEFT)
        add_rect(slide, Inches(0.4), top + Inches(0.62),
                 Inches(12.5), Inches(0.02), fill_color=LIGHT_BLUE)

    # 우측 박스
    add_rect(slide, Inches(9.8), Inches(1.4), Inches(3.2), Inches(4.8),
             fill_color=DARK_BLUE)
    note_lines = [
        "[ 분쇄 공정 특징 ]",
        "",
        "✔ 소음·진동 저감 설계",
        "✔ 자동 이물질 검출",
        "  (금속 감지기 내장)",
        "✔ 분쇄 입도 자동 조절",
        "✔ 원격 모니터링",
        "✔ 정기 유지보수",
        "  (자동 알림 시스템)",
    ]
    add_content_area(slide, note_lines,
                     Inches(9.9), Inches(1.5), Inches(3.0), Inches(4.6),
                     font_size=13, color=WHITE)


def slide_10_oil_removal(prs):
    """슬라이드 10: 탈유 시스템 상세"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "탈유 시스템 상세", "Oil Removal System Details")

    specs = [
        ("탈유 방식",   "원심분리 + 열풍 건조 복합 방식"),
        ("탈유율",      "95% 이상 (잔여 식용유 기준)"),
        ("원심분리",    "회전 속도 3,000 RPM, 처리량 300 kg/h"),
        ("열풍 온도",   "80 ~ 120°C 가변 제어"),
        ("건조 시간",   "평균 5분/배치"),
        ("회수 식용유", "바이오디젤 원료로 전량 재활용"),
        ("세척 시스템", "자동 세정(CIP) 내장, 1일 1회 자동 세척"),
        ("배출물 처리", "식용유 회수 탱크 → 바이오디젤 정제 라인 연결"),
    ]

    for i, (label, value) in enumerate(specs):
        top  = Inches(1.4 + i * 0.7)
        fill = MID_BLUE if i % 2 == 0 else DARK_BLUE
        add_rect(slide, Inches(0.4), top, Inches(2.6), Inches(0.6), fill_color=fill)
        add_textbox(slide, label,
                    Inches(0.5), top, Inches(2.4), Inches(0.6),
                    font_size=13, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
        add_textbox(slide, value,
                    Inches(3.2), top, Inches(9.8), Inches(0.6),
                    font_size=13, bold=False, color=DARK_GRAY, align=PP_ALIGN.LEFT)
        add_rect(slide, Inches(0.4), top + Inches(0.62),
                 Inches(12.5), Inches(0.02), fill_color=LIGHT_BLUE)

    # 우측 박스
    add_rect(slide, Inches(9.8), Inches(1.4), Inches(3.2), Inches(4.8),
             fill_color=GREEN)
    note_lines = [
        "[ 탈유 효과 ]",
        "",
        "✔ 식용유 회수율 95%↑",
        "✔ 바이오디젤 원료 공급",
        "✔ 재생 플라스틱 품질",
        "  오염 방지",
        "✔ 폐수 발생 최소화",
        "✔ 탄소 배출 저감",
    ]
    add_content_area(slide, note_lines,
                     Inches(9.9), Inches(1.5), Inches(3.0), Inches(4.6),
                     font_size=13, color=WHITE)


def slide_11_recovery(prs):
    """슬라이드 11: 회수 및 재자원화"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "회수 및 재자원화", "Recovery & Recycling")

    streams = [
        ("플라스틱 파쇄물", ["세척 → 건조 → 재생 펠릿 제조", "재생 PET/PP 원료로 판매", "품질: 식품 접촉 등급 이하 재활용"]),
        ("폐식용유",         ["원심분리 회수 → 정제", "바이오디젤(B5/B20) 원료", "CO₂ 저감 기여"]),
        ("라벨·뚜껑",        ["별도 수거 라인 분리", "PP/PE 재활용 라인 투입", "소각 최소화"]),
        ("기타 잔재",         ["금속류: 고철 수거", "이물질: 고형연료(SRF) 활용", "매립 제로 목표"]),
    ]

    for i, (title, bullets) in enumerate(streams):
        col = i % 2
        row = i // 2
        left = Inches(0.4 + col * 6.5)
        top  = Inches(1.4 + row * 2.7)
        w    = Inches(6.1)
        h    = Inches(2.5)

        add_rect(slide, left, top, w, h,
                 fill_color=LIGHT_GRAY, line_color=MID_BLUE, line_width=Pt(1))
        add_rect(slide, left, top, w, Inches(0.45), fill_color=MID_BLUE)
        add_textbox(slide, title,
                    left + Inches(0.1), top, w - Inches(0.2), Inches(0.45),
                    font_size=14, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
        add_content_area(slide, bullets,
                         left + Inches(0.15), top + Inches(0.5),
                         w - Inches(0.3), h - Inches(0.6),
                         font_size=13, color=DARK_GRAY)

    # 자원 회수율 배지
    add_badge(slide, "자원 회수율 목표: 90% 이상",
              Inches(3.5), Inches(7.0), width=Inches(5.5), height=Inches(0.45),
              fill=GREEN)


def slide_12_effects(prs):
    """슬라이드 12: 기대 효과"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "기대 효과", "Expected Benefits")

    effects = [
        ("🌿 환경적 효과", GREEN,
         ["CO₂ 배출 연간 약 2,000톤 저감",
          "플라스틱 폐기물 매립 제로 목표",
          "식용유 하수 유입 방지 (수질 개선)"]),
        ("💰 경제적 효과", DARK_BLUE,
         ["인건비 절감 70% 이상",
          "재생원료 판매 수익 연간 수억 원",
          "폐식용유 → 바이오디젤 수익화"]),
        ("🤝 사회적 효과", MID_BLUE,
         ["ESG 경영 지표 향상",
          "순환경제 비즈니스 모델 구축",
          "지역사회 환경 개선 기여"]),
        ("⚙ 기술적 효과", RGBColor(0x8B, 0x00, 0x8B),  # purple
         ["AI/NIR 기술 국산화 및 경쟁력 강화",
          "해외 수출 모델 개발 가능",
          "스마트 팩토리 연계 확장성"]),
    ]

    for i, (title, color, bullets) in enumerate(effects):
        col = i % 2
        row = i // 2
        left = Inches(0.4 + col * 6.5)
        top  = Inches(1.4 + row * 2.7)
        w    = Inches(6.1)
        h    = Inches(2.5)

        add_rect(slide, left, top, w, h,
                 fill_color=LIGHT_GRAY, line_color=color, line_width=Pt(2))
        add_rect(slide, left, top, w, Inches(0.5), fill_color=color)
        add_textbox(slide, title,
                    left + Inches(0.1), top, w - Inches(0.2), Inches(0.5),
                    font_size=15, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
        add_content_area(slide, bullets,
                         left + Inches(0.15), top + Inches(0.55),
                         w - Inches(0.3), h - Inches(0.65),
                         font_size=13, color=DARK_GRAY)


def slide_13_schedule(prs):
    """슬라이드 13: 추진 일정"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "추진 일정", "Project Schedule (Gantt)")

    phases = [
        ("Phase 1\n(1~3개월)",  "기본 설계 및 AI 모델 개발",
         ["시스템 기본 설계 및 사양 확정",
          "AI 비전 모델 학습 및 검증",
          "NIR 센서 선정 및 사양 협의"]),
        ("Phase 2\n(4~6개월)",  "시제품 제작 및 테스트",
         ["분쇄·탈유 장치 제작",
          "AI+NIR 통합 시스템 조립",
          "실험실 환경 성능 테스트"]),
        ("Phase 3\n(7~9개월)",  "현장 설치 및 시운전",
         ["니신 공장 현장 설치",
          "현장 환경 최적화 튜닝",
          "운영자 교육 및 매뉴얼 작성"]),
        ("Phase 4\n(10~12개월)", "성능 검증 및 양산",
         ["KPI 성능 검증 (인식률·탈유율·회수율)",
          "양산 모델 확정",
          "납품 및 사후 서비스 체계 구축"]),
    ]

    bar_colors = [ACCENT, MID_BLUE, DARK_BLUE, GREEN]

    for i, (phase, milestone, tasks) in enumerate(phases):
        top = Inches(1.4 + i * 1.45)

        # 페이즈 라벨
        add_rect(slide, Inches(0.4), top, Inches(1.5), Inches(1.3),
                 fill_color=bar_colors[i])
        add_textbox(slide, phase,
                    Inches(0.4), top + Inches(0.3), Inches(1.5), Inches(0.7),
                    font_size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        # 마일스톤
        add_textbox(slide, milestone,
                    Inches(2.1), top, Inches(3.5), Inches(0.5),
                    font_size=14, bold=True, color=DARK_BLUE, align=PP_ALIGN.LEFT)

        # 태스크
        task_text = "  •  " + "\n  •  ".join(tasks)
        add_textbox(slide, task_text,
                    Inches(2.1), top + Inches(0.5), Inches(10.8), Inches(0.8),
                    font_size=12, bold=False, color=DARK_GRAY, align=PP_ALIGN.LEFT)

        # 간트 바
        bar_left = Inches(5.8 + i * 1.85)
        add_rect(slide, bar_left, top + Inches(0.1),
                 Inches(1.5), Inches(0.55), fill_color=bar_colors[i])

        # 구분선
        add_rect(slide, Inches(0.4), top + Inches(1.35),
                 Inches(12.5), Inches(0.03), fill_color=LIGHT_BLUE)


def slide_14_budget(prs):
    """슬라이드 14: 예산 계획"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, "예산 계획", "Budget Plan")

    # 총 사업비
    add_rect(slide, Inches(0.4), Inches(1.3), Inches(12.5), Inches(0.7),
             fill_color=DARK_BLUE)
    add_textbox(slide, "총 사업비: 약 5억 원 (500,000,000원)",
                Inches(0.5), Inches(1.3), Inches(12.0), Inches(0.7),
                font_size=20, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    budget_items = [
        ("AI 시스템 개발",       "1.5억 원",  30, ACCENT),
        ("NIR 장비",             "0.8억 원",  16, MID_BLUE),
        ("분쇄/탈유 장치",       "1.2억 원",  24, DARK_BLUE),
        ("시스템 통합/설치",     "0.8억 원",  16, GREEN),
        ("기타 (운영/관리)",     "0.7억 원",  14, RGBColor(0xFF, 0x80, 0x00)),
    ]

    bar_max_w = Inches(6.0)

    for i, (label, amount, pct, color) in enumerate(budget_items):
        top = Inches(2.2 + i * 0.9)

        # 레이블
        add_textbox(slide, label,
                    Inches(0.4), top, Inches(3.0), Inches(0.6),
                    font_size=14, bold=False, color=DARK_GRAY, align=PP_ALIGN.LEFT)

        # 바
        bar_w = bar_max_w * pct / 100
        add_rect(slide, Inches(3.6), top + Inches(0.05), bar_w, Inches(0.5),
                 fill_color=color)

        # 금액
        add_textbox(slide, amount,
                    Inches(3.6) + bar_w + Inches(0.1), top, Inches(1.5), Inches(0.6),
                    font_size=14, bold=True, color=DARK_GRAY, align=PP_ALIGN.LEFT)

    # 비고
    note_lines = [
        "※ 세부 항목은 실시 설계 단계에서 조정 가능",
        "※ 정부 R&D 보조금 별도 신청 예정",
        "※ 환율 변동에 따른 NIR 장비 가격 변동 가능",
    ]
    add_content_area(slide, note_lines,
                     Inches(0.4), Inches(6.8), Inches(12.5), Inches(0.8),
                     font_size=12, color=DARK_GRAY)


def slide_15_conclusion(prs):
    """슬라이드 15: 결론 및 향후 계획"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, DARK_BLUE)

    # 상단 장식
    add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.12), fill_color=ACCENT)

    # 제목
    add_textbox(slide, "결론 및 향후 계획",
                Inches(0.5), Inches(0.2), Inches(12.0), Inches(0.8),
                font_size=28, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rect(slide, Inches(4.0), Inches(0.95), Inches(5.3), Inches(0.05),
             fill_color=ACCENT)

    # 핵심 요약
    add_rect(slide, Inches(0.4), Inches(1.2), Inches(7.8), Inches(3.0),
             fill_color=MID_BLUE)
    add_textbox(slide, "핵심 요약",
                Inches(0.5), Inches(1.2), Inches(7.5), Inches(0.5),
                font_size=16, bold=True, color=ACCENT, align=PP_ALIGN.LEFT)
    summary_lines = [
        "✔ AI+NIR 기술 융합으로 식용유 병 자동 분류·회수",
        "✔ 분쇄·탈유·재자원화 일체형 장치 (처리 500kg/h)",
        "✔ 인식률 99% / 탈유율 95% / 자원회수율 90%",
        "✔ ESG 경영 강화 및 탄소중립 목표 기여",
        "✔ 12개월 내 현장 적용 완료 목표",
    ]
    add_content_area(slide, summary_lines,
                     Inches(0.5), Inches(1.75), Inches(7.5), Inches(2.3),
                     font_size=14, color=WHITE)

    # 향후 확장 계획
    add_rect(slide, Inches(8.4), Inches(1.2), Inches(4.5), Inches(3.0),
             fill_color=DARK_BLUE, line_color=ACCENT, line_width=Pt(1))
    add_textbox(slide, "향후 확장 계획",
                Inches(8.5), Inches(1.2), Inches(4.2), Inches(0.5),
                font_size=16, bold=True, color=ACCENT, align=PP_ALIGN.LEFT)
    expand_lines = [
        "→ 간장·소스류 등 타 용기 적용",
        "→ 소형 가정용 장치 개발",
        "→ 동남아·유럽 시장 수출",
        "→ SaaS 기반 AI 서비스 모델",
    ]
    add_content_area(slide, expand_lines,
                     Inches(8.5), Inches(1.75), Inches(4.2), Inches(2.3),
                     font_size=14, color=WHITE)

    # 연락처
    add_rect(slide, Inches(0.4), Inches(4.4), Inches(12.5), Inches(1.5),
             fill_color=RGBColor(0x00, 0x1A, 0x33))
    contact_lines = [
        "📞  연락처 및 문의",
        "담당: 제안 담당팀  |  E-mail: proposal@example.com  |  Tel: 02-0000-0000",
    ]
    add_content_area(slide, contact_lines,
                     Inches(0.6), Inches(4.5), Inches(12.0), Inches(1.3),
                     font_size=15, color=WHITE)

    # 하단 배지
    badge_data = [
        ("AI Vision", Inches(0.5)),
        ("NIR 분광", Inches(3.1)),
        ("자원순환", Inches(5.7)),
        ("ESG 경영", Inches(8.3)),
        ("순환경제", Inches(10.9)),
    ]
    for label, lft in badge_data:
        add_badge(slide, label, lft, Inches(6.2), width=Inches(2.3), height=Inches(0.45))

    # 하단 장식
    add_rect(slide, Inches(0), Inches(7.38), SLIDE_W, Inches(0.12), fill_color=ACCENT)


# ────────────────────────────────────────────────────────────
# 메인 실행
# ────────────────────────────────────────────────────────────

def main():
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H

    print("슬라이드 생성 중...")

    slide_01_cover(prs)
    print("  [1/15] 표지 완료")

    slide_02_toc(prs)
    print("  [2/15] 목차 완료")

    slide_03_overview(prs)
    print("  [3/15] 사업 개요 완료")

    slide_04_background(prs)
    print("  [4/15] 기술 배경 및 필요성 완료")

    slide_05_ai_vision(prs)
    print("  [5/15] 핵심 기술 AI 비전 완료")

    slide_06_nir(prs)
    print("  [6/15] 핵심 기술 NIR 완료")

    slide_07_system_diagram(prs)
    print("  [7/15] 시스템 구성도 완료")

    slide_08_process(prs)
    print("  [8/15] 공정 프로세스 흐름 완료")

    slide_09_crusher(prs)
    print("  [9/15] 분쇄 시스템 완료")

    slide_10_oil_removal(prs)
    print("  [10/15] 탈유 시스템 완료")

    slide_11_recovery(prs)
    print("  [11/15] 회수 및 재자원화 완료")

    slide_12_effects(prs)
    print("  [12/15] 기대 효과 완료")

    slide_13_schedule(prs)
    print("  [13/15] 추진 일정 완료")

    slide_14_budget(prs)
    print("  [14/15] 예산 계획 완료")

    slide_15_conclusion(prs)
    print("  [15/15] 결론 완료")

    prs.save(OUTPUT_PATH)
    print(f"\n✅ PPTX 파일 생성 완료: {OUTPUT_PATH}")

    if os.path.exists(IMAGE_PATH):
        print("   ✔ 표지에 JPG 이미지 삽입됨")
    else:
        print("   ⚠ JPG 이미지를 찾지 못하여 이미지 없이 생성됨")


if __name__ == "__main__":
    main()
