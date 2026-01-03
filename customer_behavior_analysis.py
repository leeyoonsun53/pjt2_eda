"""
==============================================================================
고객 행동 분석 스크립트 (Customer Behavior Analysis)
==============================================================================

Olist 브라질 이커머스 데이터를 활용하여 5가지 핵심 고객 행동 분석을 수행합니다.
이 분석들은 실제 비즈니스에서 마케팅 전략 수립, 고객 관리, 매출 예측 등에 활용됩니다.

[분석 항목]
1. RFM 분석 - 고객을 가치에 따라 세분화하여 맞춤 마케팅 전략 수립
2. CLV 분석 - 고객 생애 가치를 계산하여 투자 대비 수익 예측
3. 구매 패턴 분석 - 시간대/요일/월별 트렌드를 파악하여 마케팅 타이밍 최적화
4. 지역별 분석 - 지역별 소비 패턴을 파악하여 지역 맞춤 전략 수립
5. 만족도 분석 - 고객 만족도와 배송의 관계를 분석하여 서비스 품질 개선

[사용 방법]
    python customer_behavior_analysis.py

[출력]
    output/customer_behavior/ 폴더에 분석 결과 저장

Author: Auto-generated
Date: 2024
"""

# ==============================================================================
# 라이브러리 임포트
# ==============================================================================

import os                        # 파일/폴더 경로 처리
import pandas as pd              # 데이터 분석 (DataFrame)
import numpy as np               # 수치 연산 (배열, 수학 함수)
import matplotlib.pyplot as plt  # 데이터 시각화
import seaborn as sns            # 고급 시각화 (통계 그래프)
from datetime import datetime    # 날짜/시간 처리
import warnings                  # 경고 메시지 관리

# 경고 메시지 무시 (깔끔한 출력을 위해)
warnings.filterwarnings('ignore')

# ==============================================================================
# 시각화 설정
# ==============================================================================

# 한글 폰트 설정 (Windows: 맑은 고딕)
plt.rcParams['font.family'] = 'Malgun Gothic'
# 마이너스 기호 깨짐 방지
plt.rcParams['axes.unicode_minus'] = False

# ==============================================================================
# 경로 설정
# ==============================================================================

DATASET_DIR = 'dataset'                    # 원본 데이터 폴더
OUTPUT_DIR = 'output/customer_behavior'    # 분석 결과 저장 폴더

# 결과 저장 폴더 생성 (없으면 생성, 있으면 무시)
os.makedirs(OUTPUT_DIR, exist_ok=True)


# ==============================================================================
# 데이터 로드 함수
# ==============================================================================

def load_data():
    """
    모든 데이터셋을 로드하고 필요한 전처리를 수행합니다.

    [Olist 데이터셋 구조]
    이 데이터셋은 브라질 이커머스 플랫폼 Olist의 실제 거래 데이터입니다.

    - customers: 고객 정보 (ID, 위치)
    - orders: 주문 정보 (주문 상태, 날짜)
    - order_items: 주문 상품 정보 (가격, 수량)
    - payments: 결제 정보 (결제 방법, 금액)
    - reviews: 리뷰 정보 (평점, 내용)
    - products: 상품 정보 (카테고리, 크기)
    - category_trans: 카테고리 번역 (포르투갈어 → 영어)

    [데이터 관계]
    orders ─┬─ customers (customer_id)
            ├─ order_items (order_id) ─── products (product_id)
            ├─ payments (order_id)
            └─ reviews (order_id)

    Returns:
        dict: 각 데이터셋을 담은 딕셔너리
    """
    print("데이터 로딩 중...")

    # --------------------------------------------------
    # 1단계: CSV 파일들 로드
    # --------------------------------------------------
    # f-string을 사용한 경로 조합: f'{폴더}/{파일명}'
    customers = pd.read_csv(f'{DATASET_DIR}/olist_customers_dataset.csv')
    orders = pd.read_csv(f'{DATASET_DIR}/olist_orders_dataset.csv')
    order_items = pd.read_csv(f'{DATASET_DIR}/olist_order_items_dataset.csv')
    payments = pd.read_csv(f'{DATASET_DIR}/olist_order_payments_dataset.csv')
    reviews = pd.read_csv(f'{DATASET_DIR}/olist_order_reviews_dataset.csv')
    products = pd.read_csv(f'{DATASET_DIR}/olist_products_dataset.csv')
    category_trans = pd.read_csv(f'{DATASET_DIR}/product_category_name_translation.csv')

    # --------------------------------------------------
    # 2단계: 날짜 컬럼 변환
    # --------------------------------------------------
    # CSV에서 읽은 날짜는 문자열 타입이므로 datetime으로 변환 필요
    # datetime 타입으로 변환하면 날짜 연산(차이 계산, 추출 등)이 가능
    date_cols = [
        'order_purchase_timestamp',       # 주문 시각
        'order_approved_at',              # 결제 승인 시각
        'order_delivered_carrier_date',   # 배송사 인계 시각
        'order_delivered_customer_date',  # 고객 수령 시각
        'order_estimated_delivery_date'   # 예상 배송일
    ]

    for col in date_cols:
        # pd.to_datetime(): 문자열 → datetime 변환
        # 자동으로 다양한 날짜 형식 인식
        orders[col] = pd.to_datetime(orders[col])

    # --------------------------------------------------
    # 3단계: 로드 결과 출력
    # --------------------------------------------------
    print(f"  - Customers: {len(customers):,} rows")
    print(f"  - Orders: {len(orders):,} rows")
    print(f"  - Order Items: {len(order_items):,} rows")
    print(f"  - Payments: {len(payments):,} rows")
    print(f"  - Reviews: {len(reviews):,} rows")

    # 딕셔너리로 반환하여 이름으로 접근 가능하게 함
    return {
        'customers': customers,
        'orders': orders,
        'order_items': order_items,
        'payments': payments,
        'reviews': reviews,
        'products': products,
        'category_trans': category_trans
    }


# ==============================================================================
# 분석 1: RFM 분석 (고객 세분화)
# ==============================================================================

def analysis_1_rfm(data):
    """
    RFM 분석을 통한 고객 세분화

    [RFM 분석이란?]
    고객을 3가지 지표로 평가하여 세분화하는 마케팅 분석 기법입니다.

    R (Recency, 최근성): 마지막 구매가 얼마나 최근인가?
        - 값이 작을수록 좋음 (최근에 구매함)
        - 예: 7일 전 구매 → R점수 높음, 365일 전 → R점수 낮음

    F (Frequency, 빈도): 얼마나 자주 구매하는가?
        - 값이 클수록 좋음 (자주 구매함)
        - 예: 10회 구매 → F점수 높음, 1회 → F점수 낮음

    M (Monetary, 금액): 얼마나 많이 지출하는가?
        - 값이 클수록 좋음 (많이 지출함)
        - 예: 100만원 지출 → M점수 높음, 1만원 → M점수 낮음

    [고객 세그먼트 분류]
    - Champions: RFM 모두 높음 → VIP 고객, 특별 혜택 제공
    - Loyal Customers: F가 높음 → 충성 고객, 로열티 프로그램
    - Potential Loyalists: R 높고 F 낮음 → 잠재 충성 고객, 재구매 유도
    - New Customers: R 높고 F, M 낮음 → 신규 고객, 온보딩 중요
    - At Risk: R 낮고 F 높음 → 이탈 위험 고객, 재참여 캠페인 필요
    - Hibernating: R, F 낮고 M 높음 → 휴면 고객, 재활성화 캠페인
    - Lost: R, F, M 모두 낮음 → 이탈 고객, 비용 대비 효과 검토

    [비즈니스 활용]
    - 세그먼트별 차별화된 마케팅 메시지
    - 마케팅 예산의 효율적 배분
    - 고객 이탈 예측 및 방지

    Args:
        data (dict): load_data()에서 반환된 데이터 딕셔너리

    Returns:
        tuple: (rfm DataFrame, metrics dict)
    """
    print("\n" + "="*60)
    print("분석 1: RFM 분석 (고객 세분화)")
    print("="*60)

    # --------------------------------------------------
    # 1단계: 데이터 준비
    # --------------------------------------------------
    # .copy(): 원본 데이터를 변경하지 않도록 복사본 생성
    # 이렇게 하면 다른 분석에서 원본 데이터를 그대로 사용 가능
    orders = data['orders'].copy()
    customers = data['customers'].copy()
    payments = data['payments'].copy()

    # 배송 완료된 주문만 사용 (취소, 반품 등 제외)
    # 실제 완료된 거래만 분석해야 정확한 RFM 계산 가능
    orders = orders[orders['order_status'] == 'delivered']

    # --------------------------------------------------
    # 2단계: 주문별 총 결제금액 계산
    # --------------------------------------------------
    # 하나의 주문에 여러 결제 건이 있을 수 있음 (분할 결제 등)
    # groupby().sum(): 주문ID별로 결제금액 합계
    # reset_index(): 그룹화된 결과를 다시 일반 DataFrame으로 변환
    order_payments = payments.groupby('order_id')['payment_value'].sum().reset_index()

    # --------------------------------------------------
    # 3단계: 데이터 병합 (Join)
    # --------------------------------------------------
    # merge(): SQL의 JOIN과 동일한 기능
    # on='customer_id': 이 컬럼을 기준으로 병합
    df = orders.merge(customers, on='customer_id')
    df = df.merge(order_payments, on='order_id')

    # --------------------------------------------------
    # 4단계: RFM 계산을 위한 기준일 설정
    # --------------------------------------------------
    # 분석 기준일: 데이터의 마지막 날짜 + 1일
    # 이렇게 해야 가장 최근 구매도 Recency가 최소 1일이 됨
    analysis_date = df['order_purchase_timestamp'].max() + pd.Timedelta(days=1)

    # --------------------------------------------------
    # 5단계: 고객별 RFM 값 계산
    # --------------------------------------------------
    # groupby('customer_unique_id'): 고객 고유 ID별로 그룹화
    # agg(): 여러 집계 함수를 한 번에 적용

    rfm = df.groupby('customer_unique_id').agg({
        # Recency: (기준일 - 마지막 구매일).days
        # lambda x: 익명 함수, x는 해당 고객의 모든 구매일
        # x.max(): 가장 최근 구매일
        'order_purchase_timestamp': lambda x: (analysis_date - x.max()).days,

        # Frequency: 고유 주문 수 (nunique = number of unique)
        'order_id': 'nunique',

        # Monetary: 총 결제금액 합계
        'payment_value': 'sum'
    }).reset_index()

    # 컬럼명 변경 (가독성 향상)
    rfm.columns = ['customer_unique_id', 'recency', 'frequency', 'monetary']

    # --------------------------------------------------
    # 6단계: RFM 점수 부여 (1-5점)
    # --------------------------------------------------
    # pd.qcut(): 데이터를 동일한 개수로 분할 (분위수 기반)
    # 예: 5개 그룹으로 나누면 각 그룹에 전체의 20%씩 할당

    # R_score: Recency는 낮을수록 좋으므로 라벨 역순 [5,4,3,2,1]
    # (Recency가 낮은 그룹 = 5점, 높은 그룹 = 1점)
    rfm['R_score'] = pd.qcut(
        rfm['recency'],
        5,                              # 5개 구간
        labels=[5, 4, 3, 2, 1],         # 라벨 (역순)
        duplicates='drop'               # 중복값 처리
    )

    # F_score: Frequency는 높을수록 좋으므로 정순 [1,2,3,4,5]
    # rank(method='first'): 동일 값 처리 방법 (먼저 나온 것에 낮은 순위)
    rfm['F_score'] = pd.qcut(
        rfm['frequency'].rank(method='first'),
        5,
        labels=[1, 2, 3, 4, 5],
        duplicates='drop'
    )

    # M_score: Monetary도 높을수록 좋으므로 정순
    rfm['M_score'] = pd.qcut(
        rfm['monetary'],
        5,
        labels=[1, 2, 3, 4, 5],
        duplicates='drop'
    )

    # RFM 점수 조합 (예: "555" = Champions, "111" = Lost)
    rfm['RFM_score'] = (
        rfm['R_score'].astype(str) +
        rfm['F_score'].astype(str) +
        rfm['M_score'].astype(str)
    )

    # --------------------------------------------------
    # 7단계: 고객 세그먼트 분류
    # --------------------------------------------------
    def segment_customer(row):
        """
        RFM 점수를 기반으로 고객을 8개 세그먼트로 분류

        [분류 로직]
        각 점수의 조합에 따라 의미 있는 세그먼트로 분류
        실무에서는 비즈니스 특성에 맞게 기준 조정 필요
        """
        r = int(row['R_score'])  # Recency 점수
        f = int(row['F_score'])  # Frequency 점수
        m = int(row['M_score'])  # Monetary 점수

        # Champions: 모든 지표 우수 (최상위 고객)
        if r >= 4 and f >= 4 and m >= 4:
            return 'Champions'

        # Loyal Customers: 최근 구매 + 자주 구매
        elif r >= 4 and f >= 3:
            return 'Loyal Customers'

        # Potential Loyalists: 최근 구매 + 구매 빈도 낮음 + 지출 높음
        elif r >= 4 and f <= 2 and m >= 3:
            return 'Potential Loyalists'

        # New Customers: 최근 구매 + 구매 빈도 낮음
        elif r >= 4 and f <= 2:
            return 'New Customers'

        # At Risk: 오래전 구매 + 자주 구매했었음 (이탈 위험!)
        elif r <= 2 and f >= 4:
            return 'At Risk'

        # Hibernating: 오래전 구매 + 구매 빈도 낮음 + 지출 높았음
        elif r <= 2 and f <= 2 and m >= 3:
            return 'Hibernating'

        # Lost: 모든 지표 낮음 (이탈 고객)
        elif r <= 2 and f <= 2:
            return 'Lost'

        # Need Attention: 그 외 (중간 그룹)
        else:
            return 'Need Attention'

    # apply(): 각 행에 함수 적용
    # axis=1: 행 방향으로 적용 (각 고객에 대해)
    rfm['segment'] = rfm.apply(segment_customer, axis=1)

    # --------------------------------------------------
    # 8단계: 결과 저장
    # --------------------------------------------------
    rfm.to_csv(
        f'{OUTPUT_DIR}/1_rfm_analysis.csv',
        index=False,
        encoding='utf-8-sig'
    )

    # --------------------------------------------------
    # 9단계: 시각화
    # --------------------------------------------------
    # 2x2 그리드의 4개 차트 생성
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # --- 차트 1: 세그먼트별 고객 수 (파이 차트) ---
    segment_counts = rfm['segment'].value_counts()

    # 색상 팔레트 생성: Set3 컬러맵에서 세그먼트 수만큼 색상 추출
    colors = plt.cm.Set3(np.linspace(0, 1, len(segment_counts)))

    axes[0, 0].pie(
        segment_counts.values,
        labels=segment_counts.index,
        autopct='%1.1f%%',  # 비율 표시 형식
        colors=colors
    )
    axes[0, 0].set_title('Customer Segments Distribution', fontsize=12, fontweight='bold')

    # --- 차트 2: 세그먼트별 평균 구매금액 (수평 막대 그래프) ---
    segment_monetary = rfm.groupby('segment')['monetary'].mean().sort_values(ascending=True)
    segment_monetary.plot(kind='barh', ax=axes[0, 1], color='steelblue')
    axes[0, 1].set_xlabel('Average Monetary Value (R$)')
    axes[0, 1].set_title('Average Monetary by Segment', fontsize=12, fontweight='bold')

    # --- 차트 3: Recency 분포 (히스토그램) ---
    axes[1, 0].hist(rfm['recency'], bins=50, color='coral', alpha=0.7)
    axes[1, 0].set_xlabel('Days since last purchase')
    axes[1, 0].set_ylabel('Number of Customers')
    axes[1, 0].set_title('Recency Distribution', fontsize=12, fontweight='bold')

    # --- 차트 4: Frequency vs Monetary (산점도) ---
    # 두 변수 간의 관계를 시각적으로 확인
    axes[1, 1].scatter(
        rfm['frequency'],
        rfm['monetary'],
        alpha=0.3,  # 투명도 (겹침 확인)
        c='teal'
    )
    axes[1, 1].set_xlabel('Frequency (Number of Orders)')
    axes[1, 1].set_ylabel('Monetary Value (R$)')
    axes[1, 1].set_title('Frequency vs Monetary', fontsize=12, fontweight='bold')

    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/1_rfm_analysis.png', dpi=150, bbox_inches='tight')
    plt.close()

    # --------------------------------------------------
    # 10단계: 지표 요약
    # --------------------------------------------------
    metrics = {
        'total_customers': len(rfm),
        'avg_recency': rfm['recency'].mean(),
        'avg_frequency': rfm['frequency'].mean(),
        'avg_monetary': rfm['monetary'].mean(),
        'segments': segment_counts.to_dict()
    }

    # 결과 출력
    print(f"  총 고객 수: {metrics['total_customers']:,}")
    print(f"  평균 Recency: {metrics['avg_recency']:.1f}일")
    print(f"  평균 Frequency: {metrics['avg_frequency']:.2f}회")
    print(f"  평균 Monetary: R$ {metrics['avg_monetary']:.2f}")
    print(f"  세그먼트 분포:")
    for seg, count in segment_counts.items():
        pct = count / len(rfm) * 100
        print(f"    - {seg}: {count:,} ({pct:.1f}%)")

    return rfm, metrics


# ==============================================================================
# 분석 2: 고객 생애 가치(CLV) 분석
# ==============================================================================

def analysis_2_clv(data):
    """
    고객 생애 가치(Customer Lifetime Value) 분석

    [CLV란?]
    한 고객이 기업과의 관계 동안 창출할 것으로 예상되는 총 수익입니다.

    CLV = 평균 구매 금액 × 구매 빈도 × 고객 유지 기간

    [CLV의 중요성]
    1. 고객 획득 비용(CAC) 대비 수익성 평가
       - CLV > CAC 이면 수익성 있는 고객
    2. 마케팅 예산 배분 기준
       - CLV가 높은 고객에게 더 많은 투자
    3. 고객 세분화 기준
       - Diamond, Platinum, Gold, Silver, Bronze 등급

    [분석 지표]
    - total_orders: 총 주문 수
    - total_revenue: 총 수익 (= CLV)
    - avg_order_value: 평균 주문 금액
    - customer_lifespan: 고객 생애 기간 (첫 주문 ~ 마지막 주문)
    - repeat_rate: 재구매율 (2회 이상 구매 고객 비율)

    Args:
        data (dict): load_data()에서 반환된 데이터 딕셔너리

    Returns:
        tuple: (clv DataFrame, metrics dict)
    """
    print("\n" + "="*60)
    print("분석 2: 고객 생애 가치(CLV) 분석")
    print("="*60)

    # 데이터 준비
    orders = data['orders'].copy()
    customers = data['customers'].copy()
    payments = data['payments'].copy()

    # 배송 완료 주문만
    orders = orders[orders['order_status'] == 'delivered']

    # 주문별 결제금액 집계
    order_payments = payments.groupby('order_id')['payment_value'].sum().reset_index()

    # 데이터 병합
    df = orders.merge(customers, on='customer_id')
    df = df.merge(order_payments, on='order_id')

    # --------------------------------------------------
    # 고객별 CLV 지표 계산
    # --------------------------------------------------
    # 여러 집계 함수를 동시에 적용할 때는 리스트로 전달
    clv = df.groupby('customer_unique_id').agg({
        'order_id': 'nunique',                    # 총 주문 수
        'payment_value': ['sum', 'mean'],         # 총 금액, 평균 주문금액
        'order_purchase_timestamp': ['min', 'max'] # 첫 주문일, 마지막 주문일
    }).reset_index()

    # MultiIndex 컬럼을 단일 레벨로 변경
    clv.columns = [
        'customer_unique_id',
        'total_orders',
        'total_revenue',      # 총 수익 = CLV
        'avg_order_value',    # 평균 주문 금액
        'first_order',        # 첫 주문일
        'last_order'          # 마지막 주문일
    ]

    # 고객 생애 기간 계산 (일 수)
    # .dt.days: timedelta를 일 수로 변환
    clv['customer_lifespan'] = (clv['last_order'] - clv['first_order']).dt.days

    # 주문 간 평균 일수 계산
    # 주문 1회인 경우 0으로 처리 (무한대 방지)
    clv['avg_days_between_orders'] = clv['customer_lifespan'] / (clv['total_orders'] - 1)
    clv['avg_days_between_orders'] = clv['avg_days_between_orders'].replace([np.inf, -np.inf], 0)

    # --------------------------------------------------
    # CLV 등급 분류
    # --------------------------------------------------
    # 수익 기준으로 5등급 분류
    clv['clv_tier'] = pd.qcut(
        clv['total_revenue'],
        5,
        labels=['Bronze', 'Silver', 'Gold', 'Platinum', 'Diamond']
    )

    # 결과 저장
    clv.to_csv(f'{OUTPUT_DIR}/2_clv_analysis.csv', index=False, encoding='utf-8-sig')

    # --------------------------------------------------
    # 시각화
    # --------------------------------------------------
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # --- 차트 1: CLV 등급별 고객 수 ---
    tier_counts = clv['clv_tier'].value_counts()
    tier_order = ['Diamond', 'Platinum', 'Gold', 'Silver', 'Bronze']
    tier_counts = tier_counts.reindex(tier_order)  # 순서 지정

    # 등급별 색상 (보석 컨셉)
    colors = ['#00CED1', '#9370DB', '#FFD700', '#C0C0C0', '#CD7F32']

    axes[0, 0].bar(tier_counts.index, tier_counts.values, color=colors)
    axes[0, 0].set_xlabel('CLV Tier')
    axes[0, 0].set_ylabel('Number of Customers')
    axes[0, 0].set_title('Customer Distribution by CLV Tier', fontsize=12, fontweight='bold')

    # --- 차트 2: 등급별 평균 수익 ---
    tier_revenue = clv.groupby('clv_tier')['total_revenue'].mean().reindex(tier_order)
    axes[0, 1].bar(tier_revenue.index, tier_revenue.values, color=colors)
    axes[0, 1].set_xlabel('CLV Tier')
    axes[0, 1].set_ylabel('Average Revenue (R$)')
    axes[0, 1].set_title('Average Revenue by CLV Tier', fontsize=12, fontweight='bold')

    # --- 차트 3: 주문 빈도 분포 ---
    # range(): 막대 위치를 정수로 지정
    # align='left': 막대를 왼쪽 정렬
    axes[1, 0].hist(
        clv['total_orders'],
        bins=range(1, clv['total_orders'].max() + 2),
        color='coral',
        edgecolor='white',
        align='left'
    )
    axes[1, 0].set_xlabel('Number of Orders')
    axes[1, 0].set_ylabel('Number of Customers')
    axes[1, 0].set_title('Order Frequency Distribution', fontsize=12, fontweight='bold')
    axes[1, 0].set_xlim(0.5, 10.5)  # x축 범위 제한

    # --- 차트 4: 수익 분포 (상위 95% 이내만) ---
    # 이상치 제외하여 분포를 더 명확하게 표시
    revenue_95 = clv['total_revenue'].quantile(0.95)  # 95번째 백분위수
    axes[1, 1].hist(
        clv[clv['total_revenue'] <= revenue_95]['total_revenue'],
        bins=50,
        color='teal',
        edgecolor='white'
    )
    axes[1, 1].set_xlabel('Total Revenue (R$)')
    axes[1, 1].set_ylabel('Number of Customers')
    axes[1, 1].set_title('Revenue Distribution (Top 95%)', fontsize=12, fontweight='bold')

    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/2_clv_analysis.png', dpi=150, bbox_inches='tight')
    plt.close()

    # --------------------------------------------------
    # 지표 요약
    # --------------------------------------------------
    metrics = {
        'total_customers': len(clv),
        'total_revenue': clv['total_revenue'].sum(),
        'avg_clv': clv['total_revenue'].mean(),
        'median_clv': clv['total_revenue'].median(),  # 중앙값 (이상치 영향 적음)
        'avg_orders_per_customer': clv['total_orders'].mean(),
        'avg_order_value': clv['avg_order_value'].mean(),
        'repeat_customers': (clv['total_orders'] > 1).sum(),  # 2회 이상 구매
        'repeat_rate': (clv['total_orders'] > 1).sum() / len(clv) * 100
    }

    print(f"  총 고객 수: {metrics['total_customers']:,}")
    print(f"  총 수익: R$ {metrics['total_revenue']:,.2f}")
    print(f"  평균 CLV: R$ {metrics['avg_clv']:.2f}")
    print(f"  중앙값 CLV: R$ {metrics['median_clv']:.2f}")
    print(f"  고객당 평균 주문 수: {metrics['avg_orders_per_customer']:.2f}회")
    print(f"  평균 주문 금액: R$ {metrics['avg_order_value']:.2f}")
    print(f"  재구매 고객: {metrics['repeat_customers']:,} ({metrics['repeat_rate']:.1f}%)")

    return clv, metrics


# ==============================================================================
# 분석 3: 구매 패턴 분석 (시간대/요일/월별)
# ==============================================================================

def analysis_3_purchase_patterns(data):
    """
    시간대별, 요일별, 월별 구매 패턴 분석

    [분석 목적]
    고객이 언제 가장 많이 구매하는지 파악하여:
    1. 마케팅 타이밍 최적화 (광고, 프로모션)
    2. 고객 서비스 인력 배치
    3. 재고 및 물류 계획

    [분석 내용]
    - 시간대별: 하루 중 언제 구매가 많은가? (0-23시)
    - 요일별: 어떤 요일에 구매가 많은가? (월-일)
    - 월별: 어떤 달에 구매가 많은가? (1-12월)
    - 트렌드: 시간에 따른 판매 추이

    [datetime accessor (.dt)]
    pandas의 datetime 컬럼에서 날짜/시간 요소를 추출하는 방법:
    - .dt.hour: 시간 (0-23)
    - .dt.dayofweek: 요일 (0=월요일, 6=일요일)
    - .dt.day_name(): 요일 이름 ('Monday', 'Tuesday', ...)
    - .dt.month: 월 (1-12)
    - .dt.to_period('M'): 연-월 형식 ('2018-01')

    Args:
        data (dict): load_data()에서 반환된 데이터 딕셔너리

    Returns:
        tuple: (patterns dict, metrics dict)
    """
    print("\n" + "="*60)
    print("분석 3: 구매 패턴 분석 (시간대/요일/월별)")
    print("="*60)

    orders = data['orders'].copy()
    payments = data['payments'].copy()

    # 배송 완료 주문만
    orders = orders[orders['order_status'] == 'delivered']

    # --------------------------------------------------
    # 시간 관련 컬럼 추출
    # --------------------------------------------------
    # datetime accessor (.dt)를 사용하여 각 요소 추출
    orders['hour'] = orders['order_purchase_timestamp'].dt.hour          # 시간 (0-23)
    orders['day_of_week'] = orders['order_purchase_timestamp'].dt.dayofweek  # 요일 번호
    orders['day_name'] = orders['order_purchase_timestamp'].dt.day_name()    # 요일 이름
    orders['month'] = orders['order_purchase_timestamp'].dt.month        # 월 (1-12)
    orders['year_month'] = orders['order_purchase_timestamp'].dt.to_period('M')  # 연-월

    # 결제 금액 병합
    order_payments = payments.groupby('order_id')['payment_value'].sum().reset_index()
    orders = orders.merge(order_payments, on='order_id')

    # --------------------------------------------------
    # 시간대별 분석
    # --------------------------------------------------
    hourly = orders.groupby('hour').agg({
        'order_id': 'count',       # 주문 수
        'payment_value': 'sum'     # 매출
    }).reset_index()
    hourly.columns = ['hour', 'order_count', 'revenue']

    # --------------------------------------------------
    # 요일별 분석
    # --------------------------------------------------
    # 요일 순서 지정 (월요일부터 일요일)
    day_order = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']

    daily = orders.groupby('day_name').agg({
        'order_id': 'count',
        'payment_value': 'sum'
    }).reset_index()
    daily.columns = ['day_name', 'order_count', 'revenue']

    # Categorical 타입으로 변환하여 정렬 순서 지정
    daily['day_name'] = pd.Categorical(daily['day_name'], categories=day_order, ordered=True)
    daily = daily.sort_values('day_name')

    # --------------------------------------------------
    # 월별 분석
    # --------------------------------------------------
    monthly = orders.groupby('month').agg({
        'order_id': 'count',
        'payment_value': 'sum'
    }).reset_index()
    monthly.columns = ['month', 'order_count', 'revenue']

    # --------------------------------------------------
    # 월별 트렌드 (시계열)
    # --------------------------------------------------
    trend = orders.groupby('year_month').agg({
        'order_id': 'count',
        'payment_value': 'sum'
    }).reset_index()
    trend.columns = ['year_month', 'order_count', 'revenue']

    # 결과 저장
    hourly.to_csv(f'{OUTPUT_DIR}/3_hourly_pattern.csv', index=False, encoding='utf-8-sig')
    daily.to_csv(f'{OUTPUT_DIR}/3_daily_pattern.csv', index=False, encoding='utf-8-sig')
    monthly.to_csv(f'{OUTPUT_DIR}/3_monthly_pattern.csv', index=False, encoding='utf-8-sig')

    # --------------------------------------------------
    # 시각화
    # --------------------------------------------------
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # --- 차트 1: 시간대별 주문 수 ---
    axes[0, 0].bar(hourly['hour'], hourly['order_count'], color='steelblue')
    axes[0, 0].set_xlabel('Hour of Day')
    axes[0, 0].set_ylabel('Number of Orders')
    axes[0, 0].set_title('Orders by Hour of Day', fontsize=12, fontweight='bold')
    axes[0, 0].set_xticks(range(0, 24, 2))  # 2시간 간격 눈금

    # --- 차트 2: 요일별 주문 수 ---
    # 주말은 다른 색상으로 표시
    colors = ['coral' if d in ['Saturday', 'Sunday'] else 'steelblue'
              for d in daily['day_name']]
    axes[0, 1].bar(range(7), daily['order_count'].values, color=colors)
    axes[0, 1].set_xlabel('Day of Week')
    axes[0, 1].set_ylabel('Number of Orders')
    axes[0, 1].set_title('Orders by Day of Week', fontsize=12, fontweight='bold')
    axes[0, 1].set_xticks(range(7))
    axes[0, 1].set_xticklabels(['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'])

    # --- 차트 3: 월별 주문 수 ---
    axes[1, 0].bar(monthly['month'], monthly['order_count'], color='teal')
    axes[1, 0].set_xlabel('Month')
    axes[1, 0].set_ylabel('Number of Orders')
    axes[1, 0].set_title('Orders by Month', fontsize=12, fontweight='bold')
    axes[1, 0].set_xticks(range(1, 13))

    # --- 차트 4: 월별 트렌드 (선 그래프 + 영역) ---
    axes[1, 1].plot(
        range(len(trend)),
        trend['order_count'].values,
        marker='o',      # 데이터 포인트 마커
        color='purple'
    )
    # fill_between(): 선 아래 영역 채우기
    axes[1, 1].fill_between(
        range(len(trend)),
        trend['order_count'].values,
        alpha=0.3,  # 투명도
        color='purple'
    )
    axes[1, 1].set_xlabel('Year-Month')
    axes[1, 1].set_ylabel('Number of Orders')
    axes[1, 1].set_title('Monthly Order Trend', fontsize=12, fontweight='bold')

    # x축 레이블 설정 (3개월 간격)
    tick_positions = range(0, len(trend), 3)
    axes[1, 1].set_xticks(tick_positions)
    axes[1, 1].set_xticklabels(
        [str(trend['year_month'].iloc[i]) for i in tick_positions],
        rotation=45
    )

    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/3_purchase_patterns.png', dpi=150, bbox_inches='tight')
    plt.close()

    # --------------------------------------------------
    # 지표 요약
    # --------------------------------------------------
    # idxmax(): 최대값의 인덱스 반환
    # .loc[인덱스, 컬럼]: 해당 위치의 값 가져오기
    peak_hour = hourly.loc[hourly['order_count'].idxmax(), 'hour']
    peak_day = daily.loc[daily['order_count'].idxmax(), 'day_name']
    peak_month = monthly.loc[monthly['order_count'].idxmax(), 'month']

    # 주말 주문 비율 계산
    weekend_orders = daily[daily['day_name'].isin(['Saturday', 'Sunday'])]['order_count'].sum()
    total_orders = daily['order_count'].sum()
    weekend_ratio = weekend_orders / total_orders * 100

    # 업무시간 (9-18시) 주문 비율 계산
    business_hours = hourly[(hourly['hour'] >= 9) & (hourly['hour'] <= 18)]['order_count'].sum()
    business_hours_ratio = business_hours / hourly['order_count'].sum() * 100

    metrics = {
        'peak_hour': peak_hour,
        'peak_day': peak_day,
        'peak_month': peak_month,
        'weekend_ratio': weekend_ratio,
        'business_hours_ratio': business_hours_ratio
    }

    print(f"  피크 시간대: {metrics['peak_hour']}시")
    print(f"  피크 요일: {metrics['peak_day']}")
    print(f"  피크 월: {metrics['peak_month']}월")
    print(f"  주말 주문 비율: {metrics['weekend_ratio']:.1f}%")
    print(f"  업무시간(9-18시) 주문 비율: {metrics['business_hours_ratio']:.1f}%")

    return {'hourly': hourly, 'daily': daily, 'monthly': monthly}, metrics


# ==============================================================================
# 분석 4: 지역별 소비 행태 분석
# ==============================================================================

def analysis_4_regional(data):
    """
    지역별 소비 행태 분석

    [분석 목적]
    지역별 판매 현황을 파악하여:
    1. 지역 맞춤 마케팅 전략 수립
    2. 물류/배송 최적화
    3. 신규 시장 개척 기회 발굴

    [브라질 지역 구조]
    - State (주): 27개 (예: SP=상파울루, RJ=리우데자네이루)
    - City (도시): 주 안의 도시들

    [분석 내용]
    - 주별 총 수익, 평균 주문금액, 고객 수
    - 상위 도시별 수익
    - 지역별 선호 카테고리

    Args:
        data (dict): load_data()에서 반환된 데이터 딕셔너리

    Returns:
        tuple: (state_analysis DataFrame, metrics dict)
    """
    print("\n" + "="*60)
    print("분석 4: 지역별 소비 행태 분석")
    print("="*60)

    # 데이터 준비
    orders = data['orders'].copy()
    customers = data['customers'].copy()
    payments = data['payments'].copy()
    order_items = data['order_items'].copy()
    products = data['products'].copy()
    category_trans = data['category_trans'].copy()

    # 배송 완료 주문만
    orders = orders[orders['order_status'] == 'delivered']

    # 데이터 병합
    order_payments = payments.groupby('order_id')['payment_value'].sum().reset_index()
    df = orders.merge(customers, on='customer_id')
    df = df.merge(order_payments, on='order_id')

    # --------------------------------------------------
    # 주(State)별 분석
    # --------------------------------------------------
    state_analysis = df.groupby('customer_state').agg({
        'order_id': 'nunique',           # 총 주문 수
        'customer_unique_id': 'nunique', # 고유 고객 수
        'payment_value': ['sum', 'mean'] # 총 수익, 평균 주문금액
    }).reset_index()

    state_analysis.columns = ['state', 'total_orders', 'unique_customers',
                              'total_revenue', 'avg_order_value']

    # 수익 기준 내림차순 정렬
    state_analysis = state_analysis.sort_values('total_revenue', ascending=False)

    # --------------------------------------------------
    # 상위 도시 분석
    # --------------------------------------------------
    city_analysis = df.groupby(['customer_state', 'customer_city']).agg({
        'order_id': 'nunique',
        'payment_value': 'sum'
    }).reset_index()
    city_analysis.columns = ['state', 'city', 'total_orders', 'total_revenue']
    city_analysis = city_analysis.sort_values('total_revenue', ascending=False).head(20)

    # --------------------------------------------------
    # 지역별 선호 카테고리 분석 (선택적)
    # --------------------------------------------------
    # 여러 테이블을 연결하여 지역-카테고리 관계 분석
    items_with_category = order_items.merge(
        products[['product_id', 'product_category_name']],
        on='product_id'
    )
    items_with_category = items_with_category.merge(
        category_trans,
        on='product_category_name',
        how='left'  # 번역이 없는 카테고리도 포함
    )
    items_with_category = items_with_category.merge(
        orders[['order_id', 'customer_id']],
        on='order_id'
    )
    items_with_category = items_with_category.merge(
        customers[['customer_id', 'customer_state']],
        on='customer_id'
    )

    # 결과 저장
    state_analysis.to_csv(f'{OUTPUT_DIR}/4_state_analysis.csv', index=False, encoding='utf-8-sig')
    city_analysis.to_csv(f'{OUTPUT_DIR}/4_city_analysis.csv', index=False, encoding='utf-8-sig')

    # --------------------------------------------------
    # 시각화
    # --------------------------------------------------
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    top10_states = state_analysis.head(10)

    # --- 차트 1: 주별 총 수익 (수평 막대) ---
    # [::-1]: 역순으로 (아래에서 위로 증가하는 형태)
    # /1000000: 백만 단위로 변환
    axes[0, 0].barh(
        top10_states['state'][::-1],
        top10_states['total_revenue'][::-1] / 1000000,
        color='steelblue'
    )
    axes[0, 0].set_xlabel('Total Revenue (Million R$)')
    axes[0, 0].set_ylabel('State')
    axes[0, 0].set_title('Top 10 States by Revenue', fontsize=12, fontweight='bold')

    # --- 차트 2: 주별 평균 주문금액 ---
    axes[0, 1].barh(
        top10_states['state'][::-1],
        top10_states['avg_order_value'][::-1],
        color='coral'
    )
    axes[0, 1].set_xlabel('Average Order Value (R$)')
    axes[0, 1].set_ylabel('State')
    axes[0, 1].set_title('Average Order Value by State', fontsize=12, fontweight='bold')

    # --- 차트 3: 상위 10개 도시 ---
    axes[1, 0].barh(
        city_analysis['city'].head(10)[::-1],
        city_analysis['total_revenue'].head(10)[::-1] / 1000000,
        color='teal'
    )
    axes[1, 0].set_xlabel('Total Revenue (Million R$)')
    axes[1, 0].set_ylabel('City')
    axes[1, 0].set_title('Top 10 Cities by Revenue', fontsize=12, fontweight='bold')

    # --- 차트 4: 지역별 수익 분포 (파이 차트) ---
    # 상위 10개 주 외의 수익을 'Others'로 합계
    other_revenue = state_analysis[
        ~state_analysis['state'].isin(top10_states['state'])
    ]['total_revenue'].sum()

    pie_data = list(top10_states['total_revenue'].values) + [other_revenue]
    pie_labels = list(top10_states['state'].values) + ['Others']
    colors = plt.cm.Set3(np.linspace(0, 1, len(pie_labels)))

    axes[1, 1].pie(pie_data, labels=pie_labels, autopct='%1.1f%%', colors=colors)
    axes[1, 1].set_title('Revenue Distribution by State', fontsize=12, fontweight='bold')

    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/4_regional_analysis.png', dpi=150, bbox_inches='tight')
    plt.close()

    # --------------------------------------------------
    # 지표 요약
    # --------------------------------------------------
    total_revenue = state_analysis['total_revenue'].sum()
    top_state = state_analysis.iloc[0]

    metrics = {
        'total_states': len(state_analysis),
        'top_state': top_state['state'],
        'top_state_revenue': top_state['total_revenue'],
        'top_state_share': top_state['total_revenue'] / total_revenue * 100,
        'top_city': city_analysis.iloc[0]['city'],
        'avg_order_by_state': state_analysis['avg_order_value'].to_dict()
    }

    print(f"  분석된 주 수: {metrics['total_states']}개")
    print(f"  최고 수익 주: {metrics['top_state']} "
          f"(R$ {metrics['top_state_revenue']:,.2f}, {metrics['top_state_share']:.1f}%)")
    print(f"  최고 수익 도시: {metrics['top_city']}")
    print(f"  상위 5개 주:")
    for _, row in state_analysis.head(5).iterrows():
        print(f"    - {row['state']}: R$ {row['total_revenue']:,.2f} "
              f"(고객 {row['unique_customers']:,}명)")

    return state_analysis, metrics


# ==============================================================================
# 분석 5: 고객 만족도 & 배송 분석
# ==============================================================================

def analysis_5_satisfaction(data):
    """
    고객 만족도와 배송 시간 관계 분석

    [분석 목적]
    배송 품질이 고객 만족도에 미치는 영향을 분석하여:
    1. 서비스 품질 개선 포인트 발굴
    2. 배송 지연이 비즈니스에 미치는 영향 정량화
    3. 고객 이탈 방지 전략 수립

    [분석 내용]
    - 리뷰 점수 분포 (1-5점)
    - 배송 시간과 리뷰 점수의 상관관계
    - 정시 배송 vs 지연 배송의 만족도 차이
    - 배송 시간 분포

    [핵심 인사이트]
    배송 지연이 고객 만족도에 큰 영향을 미침:
    - 정시 배송: 평균 4.29점
    - 지연 배송: 평균 2.27점 (약 2점 하락!)

    Args:
        data (dict): load_data()에서 반환된 데이터 딕셔너리

    Returns:
        tuple: (merged DataFrame, metrics dict)
    """
    print("\n" + "="*60)
    print("분석 5: 고객 만족도 & 배송 분석")
    print("="*60)

    orders = data['orders'].copy()
    reviews = data['reviews'].copy()
    customers = data['customers'].copy()

    # 배송 완료 주문만
    orders = orders[orders['order_status'] == 'delivered']

    # --------------------------------------------------
    # 배송 관련 지표 계산
    # --------------------------------------------------
    # 실제 배송 시간 (주문 → 수령)
    orders['delivery_time'] = (
        orders['order_delivered_customer_date'] -
        orders['order_purchase_timestamp']
    ).dt.days

    # 예상 대비 실제 배송 차이 (양수 = 지연, 음수 = 빠른 배송)
    orders['estimated_vs_actual'] = (
        orders['order_delivered_customer_date'] -
        orders['order_estimated_delivery_date']
    ).dt.days

    # 정시 배송 여부 (예상일 이내 도착 = True)
    orders['on_time'] = orders['estimated_vs_actual'] <= 0

    # --------------------------------------------------
    # 리뷰 데이터 병합
    # --------------------------------------------------
    df = orders.merge(
        reviews[['order_id', 'review_score']],
        on='order_id',
        how='left'  # 리뷰가 없는 주문도 포함
    )
    df = df.merge(customers, on='customer_id')

    # --------------------------------------------------
    # 리뷰 점수 분포
    # --------------------------------------------------
    review_dist = df['review_score'].value_counts().sort_index()

    # --------------------------------------------------
    # 배송 시간 구간별 평균 리뷰
    # --------------------------------------------------
    # pd.cut(): 연속 데이터를 구간으로 나눔
    delivery_review = df.groupby(
        pd.cut(df['delivery_time'], bins=[0, 7, 14, 21, 30, 100])
    ).agg({
        'review_score': 'mean',
        'order_id': 'count'
    }).reset_index()
    delivery_review.columns = ['delivery_range', 'avg_review', 'order_count']

    # --------------------------------------------------
    # 정시 배송 vs 지연 배송 비교
    # --------------------------------------------------
    on_time_review = df.groupby('on_time')['review_score'].agg(['mean', 'count']).reset_index()
    on_time_review.columns = ['on_time', 'avg_review', 'count']

    # 결과 저장
    review_summary = pd.DataFrame({
        'score': review_dist.index,
        'count': review_dist.values,
        'percentage': review_dist.values / review_dist.sum() * 100
    })
    review_summary.to_csv(f'{OUTPUT_DIR}/5_review_distribution.csv', index=False, encoding='utf-8-sig')

    # --------------------------------------------------
    # 시각화
    # --------------------------------------------------
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # --- 차트 1: 리뷰 점수 분포 ---
    # 점수별 색상 (1점=빨강, 5점=녹색)
    colors = ['#d62728', '#ff7f0e', '#ffbb78', '#98df8a', '#2ca02c']
    axes[0, 0].bar(review_dist.index, review_dist.values, color=colors)
    axes[0, 0].set_xlabel('Review Score')
    axes[0, 0].set_ylabel('Number of Reviews')
    axes[0, 0].set_title('Review Score Distribution', fontsize=12, fontweight='bold')
    axes[0, 0].set_xticks([1, 2, 3, 4, 5])

    # --- 차트 2: 배송 시간 vs 리뷰 점수 (산점도 + 추세선) ---
    # 이상치 제외 (0-60일)
    valid_delivery = df[df['delivery_time'].between(0, 60)]

    # 산점도 (투명도 낮게 설정하여 밀도 확인)
    axes[0, 1].scatter(
        valid_delivery['delivery_time'],
        valid_delivery['review_score'],
        alpha=0.1,  # 매우 투명하게
        s=10        # 점 크기
    )

    # 추세선: 5일 단위로 평균 계산
    # // 5 * 5: 5일 단위로 그룹화 (0, 5, 10, 15, ...)
    delivery_bins = valid_delivery.groupby(
        valid_delivery['delivery_time'] // 5 * 5
    )['review_score'].mean()

    axes[0, 1].plot(
        delivery_bins.index,
        delivery_bins.values,
        color='red',
        linewidth=2,
        label='Trend'
    )
    axes[0, 1].set_xlabel('Delivery Time (Days)')
    axes[0, 1].set_ylabel('Review Score')
    axes[0, 1].set_title('Delivery Time vs Review Score', fontsize=12, fontweight='bold')
    axes[0, 1].legend()

    # --- 차트 3: 정시 배송 vs 지연 배송 ---
    labels = ['Late', 'On Time']
    avg_scores = on_time_review.sort_values('on_time')['avg_review'].values
    colors = ['coral', 'teal']

    axes[1, 0].bar(labels, avg_scores, color=colors)
    axes[1, 0].set_ylabel('Average Review Score')
    axes[1, 0].set_title('On-Time vs Late Delivery Reviews', fontsize=12, fontweight='bold')
    axes[1, 0].set_ylim(0, 5)

    # 막대 위에 값 표시
    for i, v in enumerate(avg_scores):
        axes[1, 0].text(i, v + 0.1, f'{v:.2f}', ha='center', fontweight='bold')

    # --- 차트 4: 배송 시간 분포 ---
    axes[1, 1].hist(
        valid_delivery['delivery_time'],
        bins=30,
        color='steelblue',
        edgecolor='white'
    )

    # 평균선과 중앙값선 추가
    mean_delivery = valid_delivery['delivery_time'].mean()
    median_delivery = valid_delivery['delivery_time'].median()

    # axvline(): 수직선 추가
    axes[1, 1].axvline(
        mean_delivery,
        color='red',
        linestyle='--',
        label=f'Mean: {mean_delivery:.1f} days'
    )
    axes[1, 1].axvline(
        median_delivery,
        color='orange',
        linestyle='--',
        label=f'Median: {median_delivery:.1f} days'
    )

    axes[1, 1].set_xlabel('Delivery Time (Days)')
    axes[1, 1].set_ylabel('Number of Orders')
    axes[1, 1].set_title('Delivery Time Distribution', fontsize=12, fontweight='bold')
    axes[1, 1].legend()

    plt.tight_layout()
    plt.savefig(f'{OUTPUT_DIR}/5_satisfaction_analysis.png', dpi=150, bbox_inches='tight')
    plt.close()

    # --------------------------------------------------
    # 지표 요약
    # --------------------------------------------------
    metrics = {
        'avg_review_score': df['review_score'].mean(),
        'review_5_star_ratio': (df['review_score'] == 5).sum() / len(df) * 100,
        'review_1_star_ratio': (df['review_score'] == 1).sum() / len(df) * 100,
        'avg_delivery_time': df['delivery_time'].mean(),
        'median_delivery_time': df['delivery_time'].median(),
        'on_time_rate': df['on_time'].mean() * 100,
        'on_time_avg_review': on_time_review[on_time_review['on_time'] == True]['avg_review'].values[0],
        'late_avg_review': on_time_review[on_time_review['on_time'] == False]['avg_review'].values[0]
    }

    print(f"  평균 리뷰 점수: {metrics['avg_review_score']:.2f}")
    print(f"  5점 비율: {metrics['review_5_star_ratio']:.1f}%")
    print(f"  1점 비율: {metrics['review_1_star_ratio']:.1f}%")
    print(f"  평균 배송 시간: {metrics['avg_delivery_time']:.1f}일")
    print(f"  중앙값 배송 시간: {metrics['median_delivery_time']:.1f}일")
    print(f"  정시 배송률: {metrics['on_time_rate']:.1f}%")
    print(f"  정시 배송 평균 리뷰: {metrics['on_time_avg_review']:.2f}")
    print(f"  지연 배송 평균 리뷰: {metrics['late_avg_review']:.2f}")

    return df, metrics


# ==============================================================================
# 요약 리포트 생성
# ==============================================================================

def create_summary_report(all_metrics):
    """
    전체 분석 결과를 텍스트 파일로 요약 저장

    Args:
        all_metrics (dict): 각 분석의 metrics를 담은 딕셔너리
    """
    with open(f'{OUTPUT_DIR}/analysis_summary.txt', 'w', encoding='utf-8') as f:
        f.write("="*60 + "\n")
        f.write("Olist 고객 행동 분석 요약 리포트\n")
        f.write("="*60 + "\n\n")

        # RFM 분석 요약
        f.write("1. RFM 분석 (고객 세분화)\n")
        f.write("-"*40 + "\n")
        m = all_metrics['rfm']
        f.write(f"   총 고객 수: {m['total_customers']:,}\n")
        f.write(f"   평균 Recency: {m['avg_recency']:.1f}일\n")
        f.write(f"   평균 Frequency: {m['avg_frequency']:.2f}회\n")
        f.write(f"   평균 Monetary: R$ {m['avg_monetary']:.2f}\n")
        f.write(f"   세그먼트 분포:\n")
        for seg, count in m['segments'].items():
            f.write(f"     - {seg}: {count:,}\n")

        # CLV 분석 요약
        f.write("\n2. 고객 생애 가치(CLV) 분석\n")
        f.write("-"*40 + "\n")
        m = all_metrics['clv']
        f.write(f"   총 수익: R$ {m['total_revenue']:,.2f}\n")
        f.write(f"   평균 CLV: R$ {m['avg_clv']:.2f}\n")
        f.write(f"   재구매율: {m['repeat_rate']:.1f}%\n")

        # 구매 패턴 요약
        f.write("\n3. 구매 패턴 분석\n")
        f.write("-"*40 + "\n")
        m = all_metrics['patterns']
        f.write(f"   피크 시간대: {m['peak_hour']}시\n")
        f.write(f"   피크 요일: {m['peak_day']}\n")
        f.write(f"   주말 주문 비율: {m['weekend_ratio']:.1f}%\n")

        # 지역별 분석 요약
        f.write("\n4. 지역별 분석\n")
        f.write("-"*40 + "\n")
        m = all_metrics['regional']
        f.write(f"   최고 수익 주: {m['top_state']} ({m['top_state_share']:.1f}%)\n")
        f.write(f"   최고 수익 도시: {m['top_city']}\n")

        # 만족도 분석 요약
        f.write("\n5. 고객 만족도 분석\n")
        f.write("-"*40 + "\n")
        m = all_metrics['satisfaction']
        f.write(f"   평균 리뷰 점수: {m['avg_review_score']:.2f}\n")
        f.write(f"   정시 배송률: {m['on_time_rate']:.1f}%\n")
        f.write(f"   정시 배송 평균 리뷰: {m['on_time_avg_review']:.2f}\n")
        f.write(f"   지연 배송 평균 리뷰: {m['late_avg_review']:.2f}\n")

        f.write("\n" + "="*60 + "\n")
        f.write("분석 완료\n")


# ==============================================================================
# 메인 실행 함수
# ==============================================================================

def main():
    """
    메인 실행 함수

    모든 분석을 순차적으로 실행하고 결과를 저장합니다.
    """
    print("="*60)
    print("Olist 고객 행동 분석 시작")
    print("="*60)

    # 1. 데이터 로드
    data = load_data()

    # 2. 각 분석 실행 및 결과 수집
    all_metrics = {}

    # 분석 1: RFM
    rfm, metrics = analysis_1_rfm(data)
    all_metrics['rfm'] = metrics

    # 분석 2: CLV
    clv, metrics = analysis_2_clv(data)
    all_metrics['clv'] = metrics

    # 분석 3: 구매 패턴
    patterns, metrics = analysis_3_purchase_patterns(data)
    all_metrics['patterns'] = metrics

    # 분석 4: 지역별
    regional, metrics = analysis_4_regional(data)
    all_metrics['regional'] = metrics

    # 분석 5: 만족도
    satisfaction, metrics = analysis_5_satisfaction(data)
    all_metrics['satisfaction'] = metrics

    # 3. 요약 리포트 생성
    create_summary_report(all_metrics)

    print("\n" + "="*60)
    print("모든 분석 완료!")
    print(f"결과 저장 위치: {OUTPUT_DIR}/")
    print("="*60)

    return all_metrics


# ==============================================================================
# 스크립트 진입점
# ==============================================================================

if __name__ == "__main__":
    main()
