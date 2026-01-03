"""
고객 행동 분석 PPT 생성 스크립트

=============================================================================
이 스크립트의 목적
=============================================================================
customer_behavior_analysis.py에서 생성된 고객 행동 분석 결과를
PowerPoint 프레젠테이션으로 변환합니다.

생성되는 슬라이드:
1. 제목 슬라이드 - 보고서 표지
2. 요약 슬라이드 - KPI 대시보드 형식의 핵심 지표
3. RFM 분석 슬라이드 - 고객 세분화 결과
4. CLV 분석 슬라이드 - 고객 생애 가치
5. 구매 패턴 슬라이드 - 시간/요일/월별 트렌드
6. 지역별 분석 슬라이드 - 지리적 분포
7. 만족도 분석 슬라이드 - 리뷰와 배송의 관계
8. 권장사항 슬라이드 - 비즈니스 액션 아이템

=============================================================================
create_ppt.py와의 차이점
=============================================================================
- create_ppt.py: EDA(탐색적 데이터 분석) 결과 → 기술적/데이터 중심
- create_behavior_ppt.py: 고객 행동 분석 결과 → 비즈니스 중심, KPI 대시보드

이 스크립트의 특징:
1. KPI 카드형 디자인 (숫자 강조)
2. 색상 코드로 중요도 구분
3. 비즈니스 인사이트와 액션 아이템 포함
4. 경영진 보고용 요약 형식

=============================================================================
"""

# =============================================================================
# 라이브러리 임포트
# =============================================================================
import os  # 파일 경로 조작, 파일 존재 여부 확인

# python-pptx 관련 임포트 (상세 설명은 create_ppt.py 참조)
from pptx import Presentation          # PPT 파일 객체
from pptx.util import Inches, Pt       # 크기 단위 변환
from pptx.dml.color import RGBColor    # RGB 색상 지정
from pptx.enum.text import PP_ALIGN    # 텍스트 정렬
from pptx.enum.shapes import MSO_SHAPE  # 도형 타입


# =============================================================================
# 전역 상수 설정
# =============================================================================
OUTPUT_DIR = 'output/customer_behavior'  # 분석 결과 이미지 저장 경로
PPT_FILE = 'output/Customer_Behavior_Analysis_Report.pptx'  # 생성될 PPT 파일


# =============================================================================
# add_title_slide 함수
# =============================================================================
def add_title_slide(prs):
    """
    제목 슬라이드를 생성합니다.

    Parameters:
    -----------
    prs : Presentation
        python-pptx Presentation 객체

    디자인 요소:
    -----------
    1. 중앙의 색상 배경 박스 (비즈니스 블루)
    2. 큰 메인 제목 (Customer Behavior Analysis)
    3. 부제목 (Olist E-Commerce Dataset - 5 Key Insights)

    색상 팔레트:
    -----------
    RGBColor(0, 82, 147) - 진한 비즈니스 블루 (#005293)
    create_ppt.py의 (0, 102, 153)보다 더 진한 톤으로 차별화
    """
    # 빈 레이아웃(인덱스 6)을 사용하여 완전한 커스텀 디자인 적용
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # -------------------------------------------------------------------------
    # 배경 도형 (가로 전체를 채우는 사각형 밴드)
    # -------------------------------------------------------------------------
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,  # 사각형
        0,                    # left: 왼쪽 끝
        Inches(2),            # top: 상단에서 2인치
        Inches(10),           # width: 전체 너비
        Inches(2.5)           # height: 2.5인치 높이
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(0, 82, 147)  # 진한 비즈니스 블루
    shape.line.fill.background()  # 테두리 제거

    # -------------------------------------------------------------------------
    # 메인 제목
    # -------------------------------------------------------------------------
    title_box = slide.shapes.add_textbox(
        Inches(0.5),   # left
        Inches(2.2),   # top: 배경 박스 안쪽
        Inches(9),     # width
        Inches(1)      # height
    )
    tf = title_box.text_frame  # text_frame: 텍스트 내용을 담는 컨테이너
    p = tf.paragraphs[0]       # 첫 번째 문단 (기본적으로 하나 존재)
    p.text = "Customer Behavior Analysis"
    p.font.size = Pt(44)       # 44포인트 대형 폰트
    p.font.bold = True         # 굵게
    p.font.color.rgb = RGBColor(255, 255, 255)  # 흰색
    p.alignment = PP_ALIGN.CENTER  # 가운데 정렬

    # -------------------------------------------------------------------------
    # 부제목
    # -------------------------------------------------------------------------
    sub_box = slide.shapes.add_textbox(
        Inches(0.5),
        Inches(3.2),   # top: 제목 아래
        Inches(9),
        Inches(0.8)
    )
    tf = sub_box.text_frame
    p = tf.paragraphs[0]
    p.text = "Olist E-Commerce Dataset - 5 Key Insights"
    p.font.size = Pt(24)  # 24포인트 (제목보다 작게)
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER
    # bold 설정 안함 → 일반 굵기 (부제목은 가벼운 느낌)


# =============================================================================
# add_summary_slide 함수
# =============================================================================
def add_summary_slide(prs):
    """
    핵심 지표 요약 슬라이드(Executive Summary)를 생성합니다.

    Parameters:
    -----------
    prs : Presentation
        python-pptx Presentation 객체

    이 슬라이드의 목적:
    ------------------
    경영진이나 의사결정자가 한눈에 핵심 지표를 파악할 수 있도록
    KPI 카드 형태로 중요 수치를 시각화합니다.

    슬라이드 구성:
    -------------
    상단: 4개의 KPI 카드 (총 고객 수, 총 매출, 평균 리뷰, 정시 배송률)
    하단: 5개 분석의 핵심 내용 요약 테이블

    KPI 카드 디자인 원칙:
    --------------------
    1. 큰 숫자로 값 강조 (24pt)
    2. 색상으로 카테고리 구분
    3. 간결한 라벨
    4. ROUNDED_RECTANGLE로 부드러운 느낌
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # -------------------------------------------------------------------------
    # 헤더 영역
    # -------------------------------------------------------------------------
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        0, 0,           # 좌상단
        Inches(10),     # 전체 너비
        Inches(1)       # 1인치 높이
    )
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(0, 82, 147)
    header.line.fill.background()

    # 헤더 제목
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(9), Inches(0.5))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = "Executive Summary - Key Metrics"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    # -------------------------------------------------------------------------
    # KPI 카드 데이터 정의
    # -------------------------------------------------------------------------
    # 각 튜플: (표시할 값, 라벨, 배경색)
    # 색상 선택 이유:
    # - 파란색(0,82,147): 고객 수 - 기본/중립
    # - 청록색(0,128,128): 매출 - 재정/성장 관련
    # - 주황색(255,165,0): 리뷰 점수 - 주의/관심 필요
    # - 녹색(34,139,34): 정시 배송 - 긍정적/성공
    kpis = [
        ("93,357", "Total Customers", RGBColor(0, 82, 147)),    # 총 고객 수
        ("R$ 15.4M", "Total Revenue", RGBColor(0, 128, 128)),   # 총 매출
        ("4.16", "Avg Review Score", RGBColor(255, 165, 0)),    # 평균 리뷰 점수
        ("93.2%", "On-Time Delivery", RGBColor(34, 139, 34)),   # 정시 배송률
    ]

    # 각 KPI 카드의 x 위치 (균등 배치)
    # 슬라이드 너비 10인치, 카드 너비 2.2인치, 4개 카드
    # 간격 계산: (10 - 2.2*4) / 5 = 0.24인치 (양 끝 + 카드 사이)
    # 실제로는 시각적 균형을 위해 수동 조정
    x_positions = [0.3, 2.7, 5.1, 7.5]

    # -------------------------------------------------------------------------
    # KPI 카드 동적 생성
    # -------------------------------------------------------------------------
    for i, (value, label, color) in enumerate(kpis):
        # ----- 카드 배경 (둥근 사각형) -----
        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,  # 둥근 사각형 (부드러운 느낌)
            Inches(x_positions[i]),       # x 위치
            Inches(1.3),                  # y 위치 (헤더 아래)
            Inches(2.2),                  # 너비
            Inches(1.2)                   # 높이
        )
        box.fill.solid()
        box.fill.fore_color.rgb = color  # 각 KPI별 색상
        box.line.fill.background()       # 테두리 없음

        # ----- KPI 값 (큰 숫자) -----
        val_box = slide.shapes.add_textbox(
            Inches(x_positions[i]),
            Inches(1.4),   # 카드 상단
            Inches(2.2),   # 카드 전체 너비 사용
            Inches(0.6)
        )
        tf = val_box.text_frame
        p = tf.paragraphs[0]
        p.text = value
        p.font.size = Pt(24)  # 큰 폰트로 강조
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)  # 흰색 (배경 대비)
        p.alignment = PP_ALIGN.CENTER

        # ----- KPI 라벨 (작은 설명) -----
        lbl_box = slide.shapes.add_textbox(
            Inches(x_positions[i]),
            Inches(1.95),  # 값 아래
            Inches(2.2),
            Inches(0.4)
        )
        tf = lbl_box.text_frame
        p = tf.paragraphs[0]
        p.text = label
        p.font.size = Pt(12)  # 작은 폰트
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER

    # -------------------------------------------------------------------------
    # 5개 분석 요약 테이블
    # -------------------------------------------------------------------------
    # 각 튜플: (분석 제목, 핵심 지표, 비즈니스 인사이트)
    # 이 구조로 경영진이 각 분석의 핵심을 빠르게 파악 가능
    analyses = [
        ("1. RFM Analysis", "Champions 7%, Loyal 17%, At Risk 16%",
         "고객 세분화로 맞춤 마케팅 전략 수립 가능"),
        ("2. CLV Analysis", "Avg CLV R$165, Repeat Rate 3%",
         "재구매율 향상을 위한 로열티 프로그램 필요"),
        ("3. Purchase Patterns", "Peak: 16시, Monday, August",
         "타겟 마케팅 시간대 및 시즌 최적화"),
        ("4. Regional Analysis", "SP주 37.4% 집중, Sao Paulo 1위",
         "지역별 차별화된 마케팅 전략"),
        ("5. Satisfaction", "5점 58.8%, 지연시 리뷰 2.27점",
         "배송 품질이 고객 만족도에 결정적 영향"),
    ]

    # 분석 요약 항목 동적 생성
    y_pos = 2.8  # KPI 카드 아래에서 시작

    for title, metric, insight in analyses:
        # ----- 분석 제목 (왼쪽) -----
        t_box = slide.shapes.add_textbox(
            Inches(0.5),
            Inches(y_pos),
            Inches(2.5),
            Inches(0.4)
        )
        tf = t_box.text_frame
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0, 82, 147)  # 테마 색상

        # ----- 핵심 지표 (중간) -----
        m_box = slide.shapes.add_textbox(
            Inches(3),
            Inches(y_pos),
            Inches(3),
            Inches(0.4)
        )
        tf = m_box.text_frame
        p = tf.paragraphs[0]
        p.text = metric
        p.font.size = Pt(12)
        p.font.color.rgb = RGBColor(50, 50, 50)  # 진한 회색

        # ----- 비즈니스 인사이트 (오른쪽) -----
        i_box = slide.shapes.add_textbox(
            Inches(6),
            Inches(y_pos),
            Inches(3.5),
            Inches(0.4)
        )
        tf = i_box.text_frame
        p = tf.paragraphs[0]
        p.text = insight
        p.font.size = Pt(11)
        p.font.color.rgb = RGBColor(100, 100, 100)  # 밝은 회색

        y_pos += 0.85  # 다음 행으로 이동


# =============================================================================
# add_analysis_slide 함수
# =============================================================================
def add_analysis_slide(prs, title, subtitle, image_path, insights):
    """
    분석 결과 슬라이드를 생성하는 템플릿 함수입니다.

    이 함수는 재사용 가능한 슬라이드 템플릿을 제공합니다.
    5개의 분석(RFM, CLV, 구매패턴, 지역, 만족도) 슬라이드 모두
    이 함수를 호출하여 생성됩니다.

    Parameters:
    -----------
    prs : Presentation
        python-pptx Presentation 객체
    title : str
        슬라이드 제목 (예: "1. RFM Analysis - Customer Segmentation")
    subtitle : str
        부제목/설명 (예: "Recency, Frequency, Monetary 기반 고객 세분화")
    image_path : str
        분석 결과 이미지 경로 (예: "output/customer_behavior/1_rfm_analysis.png")
    insights : list of str
        핵심 인사이트 목록 (불릿 포인트로 표시됨)

    슬라이드 레이아웃:
    -----------------
    ┌────────────────────────────────────────┐
    │ [헤더: 제목]                              │
    │ 부제목                                   │
    ├──────────────────────────┬─────────────┤
    │                          │ Key Insights │
    │    [분석 이미지]           │ • 인사이트1   │
    │    (6.5인치 너비)          │ • 인사이트2   │
    │                          │ • 인사이트3   │
    │                          │ • ...         │
    └──────────────────────────┴─────────────┘

    디자인 원칙:
    -----------
    1. 왼쪽: 시각적 데이터 (차트/그래프 이미지)
    2. 오른쪽: 핵심 인사이트 박스 (빠른 이해)
    3. 일관된 색상 테마 유지
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # -------------------------------------------------------------------------
    # 헤더 (다른 슬라이드보다 낮은 0.8인치)
    # -------------------------------------------------------------------------
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        0, 0,
        Inches(10),
        Inches(0.8)  # 일반 슬라이드(1인치)보다 낮음 → 콘텐츠 공간 확보
    )
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(0, 82, 147)
    header.line.fill.background()

    # -------------------------------------------------------------------------
    # 제목
    # -------------------------------------------------------------------------
    title_box = slide.shapes.add_textbox(
        Inches(0.3),   # 왼쪽 여백
        Inches(0.2),   # 헤더 내 위치
        Inches(9.4),   # 너비
        Inches(0.4)
    )
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title  # 파라미터로 받은 제목 사용
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    # -------------------------------------------------------------------------
    # 부제목 (헤더 아래)
    # -------------------------------------------------------------------------
    sub_box = slide.shapes.add_textbox(
        Inches(0.3),
        Inches(0.9),   # 헤더 바로 아래
        Inches(9.4),
        Inches(0.3)
    )
    tf = sub_box.text_frame
    p = tf.paragraphs[0]
    p.text = subtitle  # 파라미터로 받은 부제목
    p.font.size = Pt(12)
    p.font.color.rgb = RGBColor(100, 100, 100)  # 밝은 회색

    # -------------------------------------------------------------------------
    # 분석 이미지 (왼쪽 영역)
    # -------------------------------------------------------------------------
    if os.path.exists(image_path):
        # add_picture: 이미지를 슬라이드에 삽입
        # width만 지정하면 비율 유지하며 height 자동 계산
        slide.shapes.add_picture(
            image_path,
            Inches(0.2),    # left: 왼쪽 가장자리
            Inches(1.3),    # top: 부제목 아래
            width=Inches(6.5)  # 너비 6.5인치 (슬라이드의 약 65%)
        )
    # else: 이미지가 없으면 조용히 무시 (빈 공간으로 남음)

    # -------------------------------------------------------------------------
    # 인사이트 박스 (오른쪽 영역)
    # -------------------------------------------------------------------------
    # 둥근 사각형으로 인사이트 영역 표시
    insight_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(6.9),   # left: 이미지 오른쪽
        Inches(1.3),   # top: 이미지와 같은 높이
        Inches(2.9),   # width
        Inches(5.8)    # height: 슬라이드 하단까지
    )
    insight_box.fill.solid()
    insight_box.fill.fore_color.rgb = RGBColor(240, 248, 255)  # Alice Blue (아주 연한 파란색)
    # Alice Blue는 눈에 부드러우면서 텍스트 가독성 유지

    insight_box.line.color.rgb = RGBColor(0, 82, 147)  # 테두리: 테마 색상
    # 테두리를 추가하여 박스 영역을 명확히 구분

    # -------------------------------------------------------------------------
    # 인사이트 섹션 제목
    # -------------------------------------------------------------------------
    ins_title = slide.shapes.add_textbox(
        Inches(7),     # 박스 안쪽
        Inches(1.4),
        Inches(2.7),
        Inches(0.4)
    )
    tf = ins_title.text_frame
    p = tf.paragraphs[0]
    p.text = "Key Insights"
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 82, 147)  # 테마 색상

    # -------------------------------------------------------------------------
    # 인사이트 항목들 (불릿 포인트)
    # -------------------------------------------------------------------------
    y_pos = 1.85  # 제목 아래에서 시작

    for insight in insights:
        ins_box = slide.shapes.add_textbox(
            Inches(7),
            Inches(y_pos),
            Inches(2.7),
            Inches(0.8)    # 여러 줄 텍스트를 위한 충분한 높이
        )
        tf = ins_box.text_frame
        tf.word_wrap = True  # 자동 줄바꿈 활성화
        # word_wrap: True면 텍스트박스 너비를 넘으면 자동으로 다음 줄로

        p = tf.paragraphs[0]
        p.text = f"• {insight}"  # 불릿 포인트 추가
        p.font.size = Pt(10)     # 작은 폰트 (공간 효율)
        p.font.color.rgb = RGBColor(50, 50, 50)

        y_pos += 0.9  # 다음 인사이트로 이동


# =============================================================================
# add_recommendations_slide 함수
# =============================================================================
def add_recommendations_slide(prs):
    """
    권장사항 및 액션 아이템 슬라이드를 생성합니다.

    Parameters:
    -----------
    prs : Presentation
        python-pptx Presentation 객체

    이 슬라이드의 목적:
    ------------------
    분석 결과를 바탕으로 구체적인 비즈니스 액션을 제안합니다.
    "So What?"에 대한 답변을 제공하는 슬라이드입니다.

    디자인 특징:
    -----------
    1. 색상 코드된 세로 바로 우선순위/카테고리 구분
    2. 제목 + 상세 설명 형식
    3. 구체적인 목표 수치 포함 (예: 3% → 10%)

    권장사항 카테고리별 색상:
    -----------------------
    - 빨간색: 긴급/고객 이탈 방지
    - 주황색: 주의/개선 필요
    - 청록색: 성장/확장 기회
    - 보라색: 마케팅/타겟팅
    - 녹색: 장기/로열티 구축
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # -------------------------------------------------------------------------
    # 헤더
    # -------------------------------------------------------------------------
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        0, 0,
        Inches(10),
        Inches(0.8)
    )
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(0, 82, 147)
    header.line.fill.background()

    title_box = slide.shapes.add_textbox(
        Inches(0.3),
        Inches(0.2),
        Inches(9.4),
        Inches(0.4)
    )
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = "Recommendations & Action Items"
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    # -------------------------------------------------------------------------
    # 권장사항 데이터 정의
    # -------------------------------------------------------------------------
    # 각 튜플: (제목, 상세 내용, 색상)
    # 상세 내용에 \n으로 줄바꿈 → 여러 줄 표시
    recommendations = [
        ("Customer Retention",
         "At Risk 고객(16%) 대상 재참여 캠페인 실행\n재구매율 3% → 10% 목표 설정",
         RGBColor(220, 20, 60)),   # Crimson (진한 빨간색) - 긴급

        ("Delivery Optimization",
         "정시 배송률 93.2% → 98% 개선\n배송 지연시 리뷰 점수 2.27점 → 개선 필요",
         RGBColor(255, 140, 0)),   # Dark Orange - 주의

        ("Regional Marketing",
         "SP주 집중(37.4%) 외 RJ, MG 지역 확대\n지역별 선호 카테고리 맞춤 프로모션",
         RGBColor(0, 128, 128)),   # Teal - 성장 기회

        ("Time-based Targeting",
         "피크 시간(16시) 및 월요일 집중 마케팅\n8월 성수기 대비 재고 및 물류 준비",
         RGBColor(75, 0, 130)),    # Indigo - 마케팅

        ("Loyalty Program",
         "Champions(7%) 대상 VIP 프로그램 도입\nCLV R$165 → R$300 목표 설정",
         RGBColor(34, 139, 34)),   # Forest Green - 장기 전략
    ]

    # -------------------------------------------------------------------------
    # 권장사항 항목 동적 생성
    # -------------------------------------------------------------------------
    y_pos = 1.2  # 헤더 아래에서 시작

    for title, content, color in recommendations:
        # ----- 색상 바 (세로, 왼쪽 가장자리) -----
        # 시각적으로 카테고리를 구분하는 색상 인디케이터
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(0.3),   # left
            Inches(y_pos), # top
            Inches(0.1),   # width: 매우 좁음 (바 형태)
            Inches(1)      # height
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = color
        bar.line.fill.background()

        # ----- 권장사항 제목 -----
        t_box = slide.shapes.add_textbox(
            Inches(0.5),   # 색상 바 오른쪽
            Inches(y_pos),
            Inches(2.5),
            Inches(0.4)
        )
        tf = t_box.text_frame
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = color  # 제목도 같은 색상으로 통일

        # ----- 상세 내용 -----
        c_box = slide.shapes.add_textbox(
            Inches(0.5),
            Inches(y_pos + 0.35),  # 제목 아래
            Inches(9),             # 넓은 너비
            Inches(0.6)
        )
        tf = c_box.text_frame
        tf.word_wrap = True  # 자동 줄바꿈
        p = tf.paragraphs[0]
        p.text = content  # \n 포함된 여러 줄 텍스트
        p.font.size = Pt(11)
        p.font.color.rgb = RGBColor(50, 50, 50)

        y_pos += 1.2  # 다음 권장사항으로 이동


# =============================================================================
# create_presentation 함수 (메인 함수)
# =============================================================================
def create_presentation():
    """
    고객 행동 분석 PPT를 생성하는 메인 함수입니다.

    실행 순서:
    ---------
    1. Presentation 객체 생성 및 크기 설정
    2. 제목 슬라이드 추가
    3. 요약 슬라이드 추가 (KPI 대시보드)
    4. 5개 분석 슬라이드 추가 (템플릿 함수 재사용)
       - RFM 분석
       - CLV 분석
       - 구매 패턴 분석
       - 지역별 분석
       - 만족도 분석
    5. 권장사항 슬라이드 추가
    6. 파일 저장

    생성되는 파일:
    -------------
    output/Customer_Behavior_Analysis_Report.pptx

    총 슬라이드 수: 8장
    - 제목(1) + 요약(1) + 분석(5) + 권장사항(1)
    """
    print("고객 행동 분석 PPT 생성 시작...")

    # -------------------------------------------------------------------------
    # 프레젠테이션 초기화
    # -------------------------------------------------------------------------
    prs = Presentation()
    prs.slide_width = Inches(10)    # 10인치 너비
    prs.slide_height = Inches(7.5)  # 7.5인치 높이 (4:3 비율에 가까움)

    # -------------------------------------------------------------------------
    # 1. 제목 슬라이드
    # -------------------------------------------------------------------------
    add_title_slide(prs)
    print("  - 제목 슬라이드 생성")

    # -------------------------------------------------------------------------
    # 2. 요약 슬라이드 (Executive Summary)
    # -------------------------------------------------------------------------
    add_summary_slide(prs)
    print("  - 요약 슬라이드 생성")

    # -------------------------------------------------------------------------
    # 3. RFM 분석 슬라이드
    # -------------------------------------------------------------------------
    # add_analysis_slide 템플릿 함수를 사용
    # 이렇게 템플릿 함수를 만들면:
    # 1. 코드 중복 제거
    # 2. 일관된 디자인 유지
    # 3. 새 분석 추가 시 함수 호출만 추가하면 됨
    add_analysis_slide(
        prs,
        "1. RFM Analysis - Customer Segmentation",  # 제목
        "Recency, Frequency, Monetary 기반 고객 세분화",  # 부제목
        f"{OUTPUT_DIR}/1_rfm_analysis.png",  # 이미지 경로 (f-string)
        [  # 핵심 인사이트 리스트
            "총 93,357명의 고객 분석",
            "Champions 7% - 최우수 고객",
            "At Risk 16% - 이탈 위험 고객",
            "평균 Recency 238일",
            "평균 구매 금액 R$165"
        ]
    )
    print("  - RFM 분석 슬라이드 생성")

    # -------------------------------------------------------------------------
    # 4. CLV 분석 슬라이드
    # -------------------------------------------------------------------------
    add_analysis_slide(
        prs,
        "2. CLV Analysis - Customer Lifetime Value",
        "고객 생애 가치 분석 및 등급 분류",
        f"{OUTPUT_DIR}/2_clv_analysis.png",
        [
            "총 수익 R$ 15.4M",
            "평균 CLV R$ 165.20",
            "재구매율 단 3%",
            "Diamond 등급 고객 20%",
            "신규 고객 유치 비용 대비 유지 비용 분석 필요"
        ]
    )
    print("  - CLV 분석 슬라이드 생성")

    # -------------------------------------------------------------------------
    # 5. 구매 패턴 분석 슬라이드
    # -------------------------------------------------------------------------
    add_analysis_slide(
        prs,
        "3. Purchase Pattern Analysis",
        "시간대별, 요일별, 월별 구매 트렌드 분석",
        f"{OUTPUT_DIR}/3_purchase_patterns.png",
        [
            "피크 시간: 오후 4시(16시)",
            "피크 요일: 월요일",
            "피크 월: 8월",
            "주말 주문 비율 23%",
            "업무시간(9-18시) 62%"
        ]
    )
    print("  - 구매 패턴 슬라이드 생성")

    # -------------------------------------------------------------------------
    # 6. 지역별 분석 슬라이드
    # -------------------------------------------------------------------------
    add_analysis_slide(
        prs,
        "4. Regional Analysis - Geographic Insights",
        "주(State) 및 도시별 소비 행태 분석",
        f"{OUTPUT_DIR}/4_regional_analysis.png",
        [
            "SP주 37.4% 집중",
            "상위 3개 주: SP, RJ, MG",
            "Sao Paulo 도시 1위",
            "27개 주 전역 분포",
            "지역별 배송 최적화 필요"
        ]
    )
    print("  - 지역별 분석 슬라이드 생성")

    # -------------------------------------------------------------------------
    # 7. 만족도 분석 슬라이드
    # -------------------------------------------------------------------------
    add_analysis_slide(
        prs,
        "5. Customer Satisfaction & Delivery Analysis",
        "리뷰 점수와 배송 시간의 상관관계 분석",
        f"{OUTPUT_DIR}/5_satisfaction_analysis.png",
        [
            "평균 리뷰 점수 4.16",
            "5점 비율 58.8%",
            "정시 배송률 93.2%",
            "정시 배송시 리뷰 4.29",
            "지연 배송시 리뷰 2.27"
        ]
    )
    print("  - 만족도 분석 슬라이드 생성")

    # -------------------------------------------------------------------------
    # 8. 권장사항 슬라이드
    # -------------------------------------------------------------------------
    add_recommendations_slide(prs)
    print("  - 권장사항 슬라이드 생성")

    # -------------------------------------------------------------------------
    # PPT 파일 저장
    # -------------------------------------------------------------------------
    prs.save(PPT_FILE)
    # .save() 메서드:
    # - .pptx 형식(Open XML)으로 저장
    # - 기존 파일이 있으면 덮어쓰기
    # - 파일 경로에 폴더가 없으면 에러 (os.makedirs로 미리 생성 필요)

    print(f"\nPPT 저장 완료: {PPT_FILE}")


# =============================================================================
# 스크립트 진입점
# =============================================================================
if __name__ == "__main__":
    # 이 파일이 직접 실행될 때만 create_presentation() 호출
    #
    # 직접 실행: python create_behavior_ppt.py
    # → __name__ == "__main__" → True → 함수 실행
    #
    # import로 사용: from create_behavior_ppt import add_analysis_slide
    # → __name__ == "create_behavior_ppt" → False → 함수 실행 안함
    create_presentation()
