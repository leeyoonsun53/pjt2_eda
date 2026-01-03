"""
PPT 생성 스크립트
EDA 분석 결과를 PowerPoint 프레젠테이션으로 생성합니다.

=============================================================================
python-pptx 라이브러리 개요
=============================================================================
python-pptx는 Microsoft PowerPoint 파일(.pptx)을 생성하고 수정할 수 있는
Python 라이브러리입니다.

주요 개념:
1. Presentation (프레젠테이션)
   - PPT 파일 전체를 나타내는 최상위 객체
   - pptx.Presentation()으로 새 프레젠테이션 생성
   - 슬라이드 크기, 레이아웃 등 전체 설정 관리

2. Slide (슬라이드)
   - 프레젠테이션의 개별 페이지
   - slide_layouts에서 레이아웃 선택 후 추가
   - shapes 컬렉션을 통해 도형, 텍스트박스, 이미지 추가

3. Shape (도형)
   - 슬라이드에 배치되는 모든 요소의 기본 단위
   - 사각형, 원, 텍스트박스, 이미지 등
   - 위치(left, top)와 크기(width, height)로 배치

4. TextFrame (텍스트 프레임)
   - 텍스트를 담는 컨테이너
   - paragraphs 컬렉션으로 문단 관리
   - 각 paragraph는 여러 run(텍스트 조각)을 포함

5. Paragraph (문단)
   - 텍스트의 한 줄 또는 단락
   - font, alignment 등 서식 설정 가능
   - text 속성으로 텍스트 내용 설정

PPT 좌표 시스템:
- 원점(0, 0)은 슬라이드 좌측 상단
- 오른쪽으로 갈수록 x(left) 증가
- 아래로 갈수록 y(top) 증가
- 모든 크기는 EMU(English Metric Units) 단위 사용
- Inches(), Pt() 등 헬퍼 함수로 변환

=============================================================================
"""

# =============================================================================
# 라이브러리 임포트
# =============================================================================
import os  # 파일 경로 조작, 파일 존재 여부 확인
import pandas as pd  # 데이터 분석용 (이 스크립트에서는 직접 사용 안함, 확장성 고려)

# -----------------------------------------------------------------------------
# python-pptx 핵심 모듈 임포트
# -----------------------------------------------------------------------------
from pptx import Presentation
# Presentation: PPT 파일을 나타내는 최상위 클래스
# - 새 PPT 생성: Presentation()
# - 기존 PPT 열기: Presentation('file.pptx')
# - 저장: prs.save('output.pptx')

from pptx.util import Inches, Pt
# Inches: 인치를 EMU(English Metric Units)로 변환
# - 1인치 = 914,400 EMU
# - 예: Inches(1) = 914400 EMU
# - 슬라이드 배치에 직관적인 단위 제공
#
# Pt: 포인트를 EMU로 변환
# - 1포인트 = 12,700 EMU
# - 폰트 크기 지정에 사용
# - 예: Pt(24) = 24포인트 폰트

from pptx.dml.color import RGBColor
# RGBColor: RGB 색상 지정
# - RGBColor(255, 0, 0) = 빨간색
# - RGBColor(0, 255, 0) = 녹색
# - RGBColor(0, 0, 255) = 파란색
# - 각 값은 0-255 범위

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
# PP_ALIGN: 텍스트 가로 정렬
# - PP_ALIGN.LEFT: 왼쪽 정렬
# - PP_ALIGN.CENTER: 가운데 정렬
# - PP_ALIGN.RIGHT: 오른쪽 정렬
# - PP_ALIGN.JUSTIFY: 양쪽 정렬
#
# MSO_ANCHOR: 텍스트 세로 정렬 (이 스크립트에서는 미사용이나 확장성 고려)
# - MSO_ANCHOR.TOP: 상단 정렬
# - MSO_ANCHOR.MIDDLE: 중앙 정렬
# - MSO_ANCHOR.BOTTOM: 하단 정렬

from pptx.enum.shapes import MSO_SHAPE
# MSO_SHAPE: 미리 정의된 도형 타입
# - MSO_SHAPE.RECTANGLE: 사각형
# - MSO_SHAPE.OVAL: 타원
# - MSO_SHAPE.ROUNDED_RECTANGLE: 둥근 사각형
# - 약 180개 이상의 도형 타입 제공


# =============================================================================
# 전역 상수 설정
# =============================================================================
OUTPUT_DIR = 'output'  # EDA 분석 결과가 저장된 폴더 경로
PPT_FILE = 'output/Olist_EDA_Analysis_Report.pptx'  # 생성될 PPT 파일 경로


# =============================================================================
# 데이터셋 설명 딕셔너리
# =============================================================================
# 각 데이터셋에 대한 메타데이터를 담은 딕셔너리
# PPT 슬라이드 생성 시 이 정보를 활용하여 내용을 채움
#
# 구조:
# {
#     '데이터셋 폴더명': {
#         'name': '표시할 이름',
#         'description': '데이터셋 설명',
#         'key_insights': ['주요 인사이트 1', '인사이트 2', ...]
#     }
# }
#
# 이렇게 데이터와 프레젠테이션 로직을 분리하면:
# 1. 내용 수정이 용이 (코드 수정 없이 딕셔너리만 수정)
# 2. 일관된 형식 유지
# 3. 데이터 기반 슬라이드 자동 생성 가능
# =============================================================================
DATASET_DESCRIPTIONS = {
    # -------------------------------------------------------------------------
    # Customers Dataset (고객 데이터)
    # - 각 고객의 고유 식별자와 위치 정보
    # - 주요 분석: 고객 분포, 지역별 현황
    # -------------------------------------------------------------------------
    'olist_customers_dataset': {
        'name': 'Customers Dataset',
        'description': '고객 정보 데이터셋. 고객 ID, 위치 정보(도시, 주, 우편번호) 포함.',
        'key_insights': [
            '총 99,441명의 고객 데이터',
            '브라질 전역의 고객 분포',
            '상파울루(SP) 주에 가장 많은 고객 집중'
        ]
    },

    # -------------------------------------------------------------------------
    # Geolocation Dataset (지리 위치 데이터)
    # - 우편번호별 GPS 좌표
    # - 주요 분석: 지도 시각화, 배송 거리 계산
    # -------------------------------------------------------------------------
    'olist_geolocation_dataset': {
        'name': 'Geolocation Dataset',
        'description': '지리적 위치 데이터. 우편번호별 위도/경도 좌표 정보.',
        'key_insights': [
            '약 100만 개의 지리적 위치 데이터',
            '위도/경도 좌표 포함',
            '배송 분석 및 지역 분석에 활용 가능'
        ]
    },

    # -------------------------------------------------------------------------
    # Orders Dataset (주문 데이터)
    # - 주문의 전체 라이프사이클
    # - 주요 분석: 주문 상태, 배송 시간
    # -------------------------------------------------------------------------
    'olist_orders_dataset': {
        'name': 'Orders Dataset',
        'description': '주문 정보 데이터. 주문 상태, 구매/배송 시간 등.',
        'key_insights': [
            '총 99,441건의 주문 데이터',
            '대부분 배송 완료(delivered) 상태',
            '주문부터 배송까지의 전체 타임라인 추적 가능'
        ]
    },

    # -------------------------------------------------------------------------
    # Order Items Dataset (주문 상품 데이터)
    # - 각 주문에 포함된 상품 상세
    # - 주요 분석: 상품별 매출, 배송비 분석
    # -------------------------------------------------------------------------
    'olist_order_items_dataset': {
        'name': 'Order Items Dataset',
        'description': '주문 상품 상세 정보. 가격, 배송비, 상품ID 등.',
        'key_insights': [
            '약 112,650건의 주문 아이템',
            '상품별 가격 및 배송비 정보',
            '판매자별 상품 분석 가능'
        ]
    },

    # -------------------------------------------------------------------------
    # Order Payments Dataset (결제 데이터)
    # - 결제 수단 및 금액 정보
    # - 주요 분석: 결제 패턴, 할부 분석
    # -------------------------------------------------------------------------
    'olist_order_payments_dataset': {
        'name': 'Order Payments Dataset',
        'description': '결제 정보. 결제 방법, 할부, 금액 등.',
        'key_insights': [
            '약 103,886건의 결제 데이터',
            '신용카드가 주요 결제 수단',
            '할부 결제 패턴 분석 가능'
        ]
    },

    # -------------------------------------------------------------------------
    # Order Reviews Dataset (리뷰 데이터)
    # - 고객의 주문에 대한 평가
    # - 주요 분석: 만족도 분석, 텍스트 분석
    # -------------------------------------------------------------------------
    'olist_order_reviews_dataset': {
        'name': 'Order Reviews Dataset',
        'description': '리뷰 정보. 평점, 리뷰 제목, 내용 등.',
        'key_insights': [
            '약 99,224건의 리뷰 데이터',
            '1-5점 평점 시스템',
            '고객 만족도 분석에 활용'
        ]
    },

    # -------------------------------------------------------------------------
    # Products Dataset (상품 데이터)
    # - 판매 상품의 속성 정보
    # - 주요 분석: 카테고리 분석, 상품 특성
    # -------------------------------------------------------------------------
    'olist_products_dataset': {
        'name': 'Products Dataset',
        'description': '상품 정보. 카테고리, 크기, 무게 등.',
        'key_insights': [
            '약 32,951개의 상품 데이터',
            '73개 카테고리 존재',
            '상품 물리적 속성 정보 포함'
        ]
    },

    # -------------------------------------------------------------------------
    # Sellers Dataset (판매자 데이터)
    # - 마켓플레이스 판매자 정보
    # - 주요 분석: 판매자 분포, 판매자 성과
    # -------------------------------------------------------------------------
    'olist_sellers_dataset': {
        'name': 'Sellers Dataset',
        'description': '판매자 정보. 위치, ID 등.',
        'key_insights': [
            '약 3,095명의 판매자',
            '브라질 전역에 분포',
            '판매자 지역 분석 가능'
        ]
    },

    # -------------------------------------------------------------------------
    # Category Translation (카테고리 번역)
    # - 포르투갈어 → 영어 카테고리 매핑
    # - 주요 용도: 다국어 지원, 분석 표준화
    # -------------------------------------------------------------------------
    'product_category_name_translation': {
        'name': 'Category Translation',
        'description': '상품 카테고리 이름 번역. 포르투갈어-영어.',
        'key_insights': [
            '71개 카테고리 번역',
            '다국어 분석 지원',
            '카테고리 표준화에 활용'
        ]
    }
}


# =============================================================================
# add_title_slide 함수
# =============================================================================
def add_title_slide(prs):
    """
    제목 슬라이드를 추가합니다.

    PPT의 첫 번째 슬라이드로, 보고서의 표지 역할을 합니다.

    구성요소:
    1. 배경 색상 박스 (파란색)
    2. 메인 제목 (Olist E-Commerce Dataset)
    3. 부제목 (EDA Report)
    4. 생성 정보

    Parameters:
    -----------
    prs : Presentation
        python-pptx Presentation 객체

    슬라이드 레이아웃 이해:
    ---------------------
    prs.slide_layouts는 PPT에 포함된 슬라이드 마스터의 레이아웃들입니다.
    기본적으로 0-10 인덱스의 레이아웃이 제공됩니다:
    - [0]: 제목 슬라이드 (Title Slide)
    - [1]: 제목과 내용 (Title and Content)
    - [2]: 섹션 헤더 (Section Header)
    - [5]: 빈 슬라이드 (Blank)
    - [6]: 빈 레이아웃 (Content Only) - 가장 유연함

    여기서는 [6]을 사용하여 완전히 커스텀 디자인을 적용합니다.
    """
    # -------------------------------------------------------------------------
    # 슬라이드 레이아웃 선택 및 슬라이드 추가
    # -------------------------------------------------------------------------
    slide_layout = prs.slide_layouts[6]  # 빈 레이아웃 선택 (가장 유연)
    slide = prs.slides.add_slide(slide_layout)  # 프레젠테이션에 슬라이드 추가
    # add_slide()는 선택한 레이아웃을 기반으로 새 슬라이드를 생성하고
    # slides 컬렉션에 추가한 후 해당 슬라이드 객체를 반환합니다.

    # -------------------------------------------------------------------------
    # 배경 도형 (Header Band) 생성
    # -------------------------------------------------------------------------
    # add_shape()로 도형 추가
    # 인자: (도형타입, left, top, width, height)
    # 슬라이드 가로 전체(10인치)에 걸친 사각형 박스를 만듭니다.
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,  # 사각형 도형
        0,                    # left: 0 (왼쪽 끝)
        Inches(2),            # top: 상단에서 2인치 아래
        Inches(10),           # width: 10인치 (슬라이드 전체 너비)
        Inches(2.5)           # height: 2.5인치 높이
    )

    # 도형 채우기 설정
    shape.fill.solid()  # 단색 채우기 모드 활성화
    # fill 옵션들:
    # - solid(): 단색 채우기
    # - gradient(): 그라데이션
    # - patterned(): 패턴
    # - background(): 투명

    shape.fill.fore_color.rgb = RGBColor(0, 102, 153)  # 진한 청록색 (#006699)
    # RGB(0, 102, 153)은 차분한 비즈니스 블루 톤

    shape.line.fill.background()  # 도형 테두리 제거 (투명하게)
    # line.fill.background()는 테두리를 투명하게 만듭니다.
    # line.color.rgb = RGBColor(...)로 테두리 색상도 지정 가능

    # -------------------------------------------------------------------------
    # 메인 제목 텍스트박스
    # -------------------------------------------------------------------------
    # add_textbox()로 텍스트 영역 추가
    # 인자: (left, top, width, height)
    title_box = slide.shapes.add_textbox(
        Inches(0.5),   # left: 왼쪽 여백 0.5인치
        Inches(2.2),   # top: 상단에서 2.2인치 (배경 박스 안)
        Inches(9),     # width: 9인치 (좌우 여백 고려)
        Inches(1)      # height: 1인치
    )

    title_frame = title_box.text_frame
    # text_frame: 텍스트박스 안의 텍스트를 관리하는 객체
    # paragraphs[]: 문단 컬렉션 (최소 1개의 문단이 항상 존재)

    title_para = title_frame.paragraphs[0]  # 첫 번째 (기본) 문단
    title_para.text = "Olist E-Commerce Dataset"  # 텍스트 내용 설정

    # 폰트 스타일 설정
    title_para.font.size = Pt(44)  # 44포인트 (대형 제목)
    title_para.font.bold = True     # 굵게
    title_para.font.color.rgb = RGBColor(255, 255, 255)  # 흰색 (#FFFFFF)
    title_para.alignment = PP_ALIGN.CENTER  # 가운데 정렬
    # alignment는 문단 수준 속성으로, 해당 문단 전체에 적용됩니다.

    # -------------------------------------------------------------------------
    # 부제목 텍스트박스
    # -------------------------------------------------------------------------
    subtitle_box = slide.shapes.add_textbox(
        Inches(0.5),   # left
        Inches(3.2),   # top: 제목 아래
        Inches(9),     # width
        Inches(0.8)    # height
    )
    subtitle_frame = subtitle_box.text_frame
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.text = "EDA (Exploratory Data Analysis) Report"
    subtitle_para.font.size = Pt(28)  # 28포인트 (부제목 크기)
    subtitle_para.font.color.rgb = RGBColor(255, 255, 255)  # 흰색
    subtitle_para.alignment = PP_ALIGN.CENTER
    # bold를 설정하지 않으면 기본값(False)이 적용되어 일반 굵기가 됩니다.

    # -------------------------------------------------------------------------
    # 날짜/생성정보 텍스트박스
    # -------------------------------------------------------------------------
    date_box = slide.shapes.add_textbox(
        Inches(0.5),
        Inches(5.5),   # top: 슬라이드 하단부
        Inches(9),
        Inches(0.5)
    )
    date_frame = date_box.text_frame
    date_para = date_frame.paragraphs[0]
    date_para.text = "Generated by Python EDA Script"
    date_para.font.size = Pt(14)  # 14포인트 (작은 텍스트)
    date_para.font.color.rgb = RGBColor(100, 100, 100)  # 회색 (#646464)
    date_para.alignment = PP_ALIGN.CENTER


# =============================================================================
# add_overview_slide 함수
# =============================================================================
def add_overview_slide(prs):
    """
    데이터셋 개요 슬라이드를 추가합니다.

    전체 데이터셋의 구성을 한눈에 보여주는 슬라이드입니다.
    각 데이터셋의 이름, 행 수, 간단한 설명을 목록으로 표시합니다.

    Parameters:
    -----------
    prs : Presentation
        python-pptx Presentation 객체

    디자인 패턴:
    -----------
    1. 상단 헤더 (파란색 배경 + 흰색 제목)
    2. 내용 영역 (불릿 포인트 목록)

    이 패턴은 일관된 슬라이드 디자인을 위해 반복 사용됩니다.
    """
    slide_layout = prs.slide_layouts[6]  # 빈 레이아웃
    slide = prs.slides.add_slide(slide_layout)

    # -------------------------------------------------------------------------
    # 헤더 영역 (상단 파란색 바)
    # -------------------------------------------------------------------------
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        0,              # left: 왼쪽 끝
        0,              # top: 상단 끝
        Inches(10),     # width: 전체 너비
        Inches(1)       # height: 1인치 높이의 헤더
    )
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(0, 102, 153)
    header.line.fill.background()  # 테두리 없음

    # 헤더 내 제목 텍스트
    title_box = slide.shapes.add_textbox(
        Inches(0.5),
        Inches(0.25),  # 헤더 내 수직 중앙 정렬을 위해 조정
        Inches(9),
        Inches(0.5)
    )
    title_frame = title_box.text_frame
    title_para = title_frame.paragraphs[0]
    title_para.text = "Dataset Overview"
    title_para.font.size = Pt(32)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)

    # -------------------------------------------------------------------------
    # 데이터셋 목록 정의
    # -------------------------------------------------------------------------
    # 각 튜플: (이름, 행 수, 간단한 설명)
    # 이 데이터를 반복문으로 처리하여 일관된 형식의 목록 생성
    datasets = [
        ("Customers", "99,441 rows", "고객 정보"),
        ("Geolocation", "1,000,163 rows", "지리 좌표"),
        ("Orders", "99,441 rows", "주문 정보"),
        ("Order Items", "112,650 rows", "주문 상품"),
        ("Payments", "103,886 rows", "결제 정보"),
        ("Reviews", "99,224 rows", "리뷰 정보"),
        ("Products", "32,951 rows", "상품 정보"),
        ("Sellers", "3,095 rows", "판매자 정보"),
        ("Category Translation", "71 rows", "카테고리 번역"),
    ]

    # -------------------------------------------------------------------------
    # 목록 아이템 동적 생성
    # -------------------------------------------------------------------------
    y_pos = 1.3  # 시작 y 좌표 (헤더 아래)

    for name, rows, desc in datasets:
        # 각 항목에 대해 텍스트박스 생성
        text_box = slide.shapes.add_textbox(
            Inches(0.7),   # left: 약간의 들여쓰기
            Inches(y_pos), # top: 현재 y 위치
            Inches(8.6),   # width
            Inches(0.5)    # height
        )
        tf = text_box.text_frame
        p = tf.paragraphs[0]

        # f-string을 사용한 포맷팅
        # • 기호로 불릿 포인트 효과
        p.text = f"• {name}: {rows} - {desc}"
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(50, 50, 50)  # 진한 회색 (#323232)

        y_pos += 0.55  # 다음 항목을 위해 y 위치 증가 (줄 간격)
        # 0.55인치는 16pt 폰트에 적절한 줄 간격
        # 너무 좁으면 답답하고, 너무 넓으면 낭비


# =============================================================================
# add_dataset_slide 함수
# =============================================================================
def add_dataset_slide(prs, dataset_name, info):
    """
    각 데이터셋별 상세 슬라이드를 추가합니다.

    데이터셋의 설명, 주요 인사이트, 그리고 EDA 분석 결과 이미지를
    포함하는 슬라이드를 생성합니다.

    Parameters:
    -----------
    prs : Presentation
        python-pptx Presentation 객체
    dataset_name : str
        데이터셋 폴더명 (예: 'olist_customers_dataset')
    info : dict
        데이터셋 정보 딕셔너리
        - 'name': 표시할 이름
        - 'description': 설명 텍스트
        - 'key_insights': 주요 인사이트 리스트

    슬라이드 레이아웃:
    -----------------
    ┌──────────────────────────────────┐
    │ [헤더: 파란색 배경 + 데이터셋 이름]    │
    ├──────────────────────────────────┤
    │ 설명 텍스트                           │
    │                                      │
    │ Key Insights:                        │
    │ ✓ 인사이트 1                          │
    │ ✓ 인사이트 2                          │
    │ ✓ 인사이트 3                          │
    │                                      │
    │ [상관관계 이미지]    [분포 이미지]      │
    └──────────────────────────────────┘
    """
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # -------------------------------------------------------------------------
    # 헤더 생성 (이전 슬라이드와 동일한 패턴)
    # -------------------------------------------------------------------------
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1)
    )
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(0, 102, 153)
    header.line.fill.background()

    # 데이터셋 이름을 제목으로 사용
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(9), Inches(0.5))
    title_frame = title_box.text_frame
    title_para = title_frame.paragraphs[0]
    title_para.text = info['name']  # 딕셔너리에서 이름 가져오기
    title_para.font.size = Pt(28)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)

    # -------------------------------------------------------------------------
    # 설명 텍스트
    # -------------------------------------------------------------------------
    desc_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(9), Inches(0.8))
    desc_frame = desc_box.text_frame
    desc_para = desc_frame.paragraphs[0]
    desc_para.text = info['description']  # 데이터셋 설명
    desc_para.font.size = Pt(14)
    desc_para.font.color.rgb = RGBColor(80, 80, 80)  # 약간 밝은 회색

    # -------------------------------------------------------------------------
    # Key Insights 섹션 제목
    # -------------------------------------------------------------------------
    insights_title = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(0.4))
    insights_tf = insights_title.text_frame
    insights_p = insights_tf.paragraphs[0]
    insights_p.text = "Key Insights:"
    insights_p.font.size = Pt(18)
    insights_p.font.bold = True
    insights_p.font.color.rgb = RGBColor(0, 102, 153)  # 헤더와 같은 색상으로 통일감

    # -------------------------------------------------------------------------
    # Key Insights 내용 (동적 생성)
    # -------------------------------------------------------------------------
    y_pos = 2.5  # Insights 시작 위치

    for insight in info['key_insights']:
        insight_box = slide.shapes.add_textbox(
            Inches(0.7),   # 약간 들여쓰기
            Inches(y_pos),
            Inches(8.6),
            Inches(0.4)
        )
        insight_tf = insight_box.text_frame
        insight_p = insight_tf.paragraphs[0]
        insight_p.text = f"✓ {insight}"  # ✓ 체크 기호로 완료/확인 느낌
        insight_p.font.size = Pt(14)
        insight_p.font.color.rgb = RGBColor(50, 50, 50)
        y_pos += 0.4  # 줄 간격 (14pt 폰트에 맞게)

    # -------------------------------------------------------------------------
    # EDA 결과 이미지 추가
    # -------------------------------------------------------------------------
    # 분석 결과 폴더 경로 구성
    output_folder = os.path.join(OUTPUT_DIR, dataset_name)
    # 예: output/olist_customers_dataset/

    # 분포 분석 이미지 (3_distribution.png)
    dist_img = os.path.join(output_folder, '3_distribution.png')
    if os.path.exists(dist_img):  # 파일 존재 확인
        try:
            # add_picture: 이미지 파일을 슬라이드에 추가
            # 인자: (이미지경로, left, top, width=None, height=None)
            # width만 지정하면 비율 유지하며 자동 조정
            slide.shapes.add_picture(
                dist_img,
                Inches(5),      # left: 오른쪽 영역
                Inches(3.5),    # top: 하단 영역
                width=Inches(4.5)  # 너비 4.5인치 (높이는 자동)
            )
        except Exception:
            # 이미지 로드 실패 시 조용히 무시
            # 손상된 이미지, 메모리 부족 등의 경우
            pass

    # 상관관계 분석 이미지 (4_correlation.png)
    corr_img = os.path.join(output_folder, '4_correlation.png')
    if os.path.exists(corr_img):
        try:
            slide.shapes.add_picture(
                corr_img,
                Inches(0.3),    # left: 왼쪽 영역
                Inches(3.5),    # top: 분포 이미지와 같은 높이
                width=Inches(4.5)
            )
        except Exception:
            pass


# =============================================================================
# add_eda_detail_slide 함수
# =============================================================================
def add_eda_detail_slide(prs, dataset_name):
    """
    EDA 상세 분석 슬라이드를 추가합니다.

    결측치 분석과 범주형 변수 분석 이미지를 보여주는 추가 슬라이드입니다.
    이미지가 하나라도 존재할 때만 슬라이드를 생성합니다.

    Parameters:
    -----------
    prs : Presentation
        python-pptx Presentation 객체
    dataset_name : str
        데이터셋 폴더명

    조건부 슬라이드 생성:
    --------------------
    모든 데이터셋이 결측치나 범주형 변수를 가지는 것은 아닙니다.
    따라서 해당 분석 이미지가 존재하는 경우에만 슬라이드를 생성합니다.
    이렇게 하면 불필요한 빈 슬라이드를 방지할 수 있습니다.
    """
    output_folder = os.path.join(OUTPUT_DIR, dataset_name)

    # 표시할 이미지 파일 경로
    missing_img = os.path.join(output_folder, '2_missing_values.png')  # 결측치
    cat_img = os.path.join(output_folder, '5_categorical.png')          # 범주형

    # -------------------------------------------------------------------------
    # 조건부 슬라이드 생성
    # -------------------------------------------------------------------------
    # 두 이미지 중 하나라도 존재하면 슬라이드 생성
    if os.path.exists(missing_img) or os.path.exists(cat_img):
        slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(slide_layout)

        # 헤더 (작은 버전, 0.8인치)
        header = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(0.8)
        )
        header.fill.solid()
        header.fill.fore_color.rgb = RGBColor(0, 102, 153)
        header.line.fill.background()

        # 제목: 데이터셋 이름 + "Additional Analysis"
        # DATASET_DESCRIPTIONS에서 표시명 가져오기
        # .get()으로 안전하게 접근 (키가 없으면 빈 딕셔너리)
        # 중첩 .get()으로 'name' 키 접근 (없으면 dataset_name 사용)
        name = DATASET_DESCRIPTIONS.get(dataset_name, {}).get('name', dataset_name)

        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.4))
        title_frame = title_box.text_frame
        title_para = title_frame.paragraphs[0]
        title_para.text = f"{name} - Additional Analysis"
        title_para.font.size = Pt(24)
        title_para.font.bold = True
        title_para.font.color.rgb = RGBColor(255, 255, 255)

        # 이미지 배치 시작 y 좌표
        img_y = 1.2

        # 결측치 분석 이미지 (왼쪽)
        if os.path.exists(missing_img):
            try:
                slide.shapes.add_picture(
                    missing_img,
                    Inches(0.3),
                    Inches(img_y),
                    width=Inches(4.5)
                )
            except Exception:
                pass

        # 범주형 변수 분석 이미지 (오른쪽)
        if os.path.exists(cat_img):
            try:
                slide.shapes.add_picture(
                    cat_img,
                    Inches(5),
                    Inches(img_y),
                    width=Inches(4.5)
                )
            except Exception:
                pass


# =============================================================================
# add_summary_slide 함수
# =============================================================================
def add_summary_slide(prs):
    """
    요약 및 결론 슬라이드를 추가합니다.

    EDA 분석의 주요 발견사항을 요약하고 결론을 제시하는
    마지막 슬라이드입니다.

    Parameters:
    -----------
    prs : Presentation
        python-pptx Presentation 객체

    좋은 요약 슬라이드의 특징:
    -------------------------
    1. 핵심 발견사항만 간결하게 정리
    2. 액션 가능한 인사이트 포함
    3. 다음 단계나 권장사항 제시
    4. 시각적으로 깔끔한 레이아웃
    """
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # -------------------------------------------------------------------------
    # 헤더
    # -------------------------------------------------------------------------
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, Inches(10), Inches(1)
    )
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(0, 102, 153)
    header.line.fill.background()

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(9), Inches(0.5))
    title_frame = title_box.text_frame
    title_para = title_frame.paragraphs[0]
    title_para.text = "Summary & Conclusions"
    title_para.font.size = Pt(32)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)

    # -------------------------------------------------------------------------
    # 결론 내용 정의
    # -------------------------------------------------------------------------
    # EDA 분석 결과를 바탕으로 한 주요 발견사항들
    # 각 항목은 데이터셋 분석에서 도출된 실제 인사이트
    conclusions = [
        "Data Quality: 대부분의 데이터셋이 높은 완성도를 보임",
        "Customer Distribution: 상파울루(SP) 주에 고객이 집중되어 있음",
        "Payment Method: 신용카드가 주요 결제 수단으로 활용됨",
        "Product Categories: 73개 카테고리에 걸쳐 다양한 상품 존재",
        "Review Scores: 고객 리뷰 데이터를 통한 만족도 분석 가능",
        "Seller Network: 브라질 전역에 분포된 판매자 네트워크",
        "Geospatial Data: 위치 기반 분석 및 배송 최적화에 활용 가능",
    ]

    # -------------------------------------------------------------------------
    # 결론 항목 동적 생성
    # -------------------------------------------------------------------------
    y_pos = 1.5  # 시작 y 좌표

    for conclusion in conclusions:
        box = slide.shapes.add_textbox(
            Inches(0.7),
            Inches(y_pos),
            Inches(8.6),
            Inches(0.5)
        )
        tf = box.text_frame
        p = tf.paragraphs[0]
        p.text = f"→ {conclusion}"  # 화살표로 각 항목 표시
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(50, 50, 50)
        y_pos += 0.6  # 줄 간격 (16pt에 맞게)


# =============================================================================
# create_presentation 함수 (메인 함수)
# =============================================================================
def create_presentation():
    """
    PPT 프레젠테이션을 생성하는 메인 함수입니다.

    실행 순서:
    1. 빈 프레젠테이션 생성
    2. 슬라이드 크기 설정
    3. 제목 슬라이드 추가
    4. 개요 슬라이드 추가
    5. 각 데이터셋별 슬라이드 추가 (반복)
    6. 요약 슬라이드 추가
    7. 파일 저장

    슬라이드 크기:
    -------------
    - 기본 크기: 10 x 7.5 인치 (16:9 비율에 가까움)
    - 표준 4:3: 10 x 7.5 인치
    - 와이드스크린 16:9: 13.33 x 7.5 인치
    - 여기서는 10 x 7.5 인치 사용 (일반적인 프레젠테이션 크기)

    반환값:
    ------
    없음 (파일로 저장됨)

    생성되는 파일:
    -------------
    output/Olist_EDA_Analysis_Report.pptx
    """
    print("PPT 생성 시작...")

    # -------------------------------------------------------------------------
    # 프레젠테이션 객체 생성
    # -------------------------------------------------------------------------
    prs = Presentation()
    # 새 프레젠테이션 생성 (기존 파일을 열려면 Presentation('파일명') 사용)
    # 기본 테마와 마스터 슬라이드가 포함됩니다.

    # 슬라이드 크기 설정
    prs.slide_width = Inches(10)   # 가로 10인치
    prs.slide_height = Inches(7.5)  # 세로 7.5인치
    # EMU로 직접 설정할 수도 있음: prs.slide_width = 9144000 (10인치)

    # -------------------------------------------------------------------------
    # 1. 제목 슬라이드
    # -------------------------------------------------------------------------
    print("  - 제목 슬라이드 생성")
    add_title_slide(prs)

    # -------------------------------------------------------------------------
    # 2. 개요 슬라이드
    # -------------------------------------------------------------------------
    print("  - 개요 슬라이드 생성")
    add_overview_slide(prs)

    # -------------------------------------------------------------------------
    # 3. 각 데이터셋별 슬라이드
    # -------------------------------------------------------------------------
    # DATASET_DESCRIPTIONS 딕셔너리를 순회하며 슬라이드 생성
    # .items()는 (키, 값) 튜플의 반복자를 반환
    for dataset_name, info in DATASET_DESCRIPTIONS.items():
        print(f"  - {info['name']} 슬라이드 생성")

        # 메인 정보 슬라이드
        add_dataset_slide(prs, dataset_name, info)

        # 추가 분석 슬라이드 (이미지가 있는 경우에만)
        add_eda_detail_slide(prs, dataset_name)

    # -------------------------------------------------------------------------
    # 4. 요약 슬라이드
    # -------------------------------------------------------------------------
    print("  - 요약 슬라이드 생성")
    add_summary_slide(prs)

    # -------------------------------------------------------------------------
    # 파일 저장
    # -------------------------------------------------------------------------
    prs.save(PPT_FILE)
    # .pptx 형식으로 저장 (Open XML 형식)
    # 덮어쓰기됨 (기존 파일이 있으면)

    print(f"\nPPT 저장 완료: {PPT_FILE}")


# =============================================================================
# 스크립트 실행 진입점
# =============================================================================
if __name__ == "__main__":
    # 이 파일이 직접 실행될 때만 create_presentation() 호출
    # 다른 파일에서 import할 때는 실행되지 않음
    #
    # __name__ 변수:
    # - 직접 실행 시: "__main__"
    # - import 시: 모듈명 (예: "create_ppt")
    create_presentation()
