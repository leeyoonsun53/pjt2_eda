"""
==============================================================================
EDA (Exploratory Data Analysis) Script for Olist Dataset
==============================================================================

이 스크립트는 Olist 브라질 이커머스 데이터셋에 대한 탐색적 데이터 분석(EDA)을 수행합니다.
각 CSV 파일별로 5가지 EDA 분석을 자동으로 수행하고 결과를 output 폴더에 저장합니다.

[EDA란?]
EDA(Exploratory Data Analysis, 탐색적 데이터 분석)는 데이터를 다양한 각도에서
탐색하고 이해하는 과정입니다. 본격적인 분석이나 모델링 전에 데이터의 특성을
파악하는 필수적인 단계입니다.

[분석 항목]
1. 기본 통계 정보 (Basic Statistics) - 데이터의 크기, 타입, 기술통계
2. 결측치 분석 (Missing Value Analysis) - 누락된 데이터 파악
3. 데이터 분포 시각화 (Distribution Visualization) - 수치형 데이터의 분포
4. 상관관계 분석 (Correlation Analysis) - 변수 간의 관계
5. 범주형 데이터 분석 (Categorical Data Analysis) - 범주형 변수의 빈도

[사용 방법]
    python eda_analysis.py

[출력]
    output/<데이터셋명>/ 폴더에 각 분석 결과가 저장됩니다.

Author: Auto-generated
Date: 2024
"""

# ==============================================================================
# 라이브러리 임포트
# ==============================================================================

import os                    # 운영체제 관련 기능 (파일/폴더 경로 처리)
import pandas as pd          # 데이터 분석의 핵심 라이브러리 (DataFrame 처리)
import matplotlib.pyplot as plt  # 데이터 시각화 라이브러리
import seaborn as sns        # matplotlib 기반의 고급 시각화 라이브러리
import warnings              # 경고 메시지 관리

# FutureWarning 등 불필요한 경고 메시지 숨기기
# 실제 에러는 표시되지만, 경고는 무시하여 출력을 깔끔하게 유지
warnings.filterwarnings('ignore')

# ==============================================================================
# 시각화 설정
# ==============================================================================

# [한글 폰트 설정]
# matplotlib은 기본적으로 한글을 지원하지 않음
# Windows의 '맑은 고딕(Malgun Gothic)' 폰트를 사용하여 한글 표시
# Mac에서는 'AppleGothic', Linux에서는 'NanumGothic' 사용
plt.rcParams['font.family'] = 'Malgun Gothic'

# [마이너스 기호 설정]
# 한글 폰트 사용 시 마이너스(-) 기호가 깨지는 문제 해결
# False로 설정하면 ASCII 마이너스 기호 사용
plt.rcParams['axes.unicode_minus'] = False

# ==============================================================================
# 경로 설정 (상수)
# ==============================================================================

# [상수 명명 규칙]
# Python에서 상수는 대문자와 언더스코어로 표기 (PEP 8 스타일 가이드)
DATASET_DIR = 'dataset'   # 원본 데이터가 저장된 폴더
OUTPUT_DIR = 'output'     # 분석 결과를 저장할 폴더


# ==============================================================================
# 유틸리티 함수
# ==============================================================================

def get_csv_files():
    """
    dataset 폴더에서 CSV 파일 목록을 가져오는 함수

    [동작 원리]
    1. os.listdir()로 폴더 내 모든 파일/폴더 이름을 가져옴
    2. 리스트 컴프리헨션으로 '.csv'로 끝나는 파일만 필터링

    [리스트 컴프리헨션 설명]
    일반 for문:
        csv_files = []
        for f in os.listdir(DATASET_DIR):
            if f.endswith('.csv'):
                csv_files.append(f)

    위 코드를 한 줄로 축약한 것이 리스트 컴프리헨션:
        [f for f in os.listdir(DATASET_DIR) if f.endswith('.csv')]

    Returns:
        list: CSV 파일명 리스트 (예: ['customers.csv', 'orders.csv', ...])
    """
    csv_files = [f for f in os.listdir(DATASET_DIR) if f.endswith('.csv')]
    return csv_files


def create_output_folder(file_name):
    """
    각 데이터 파일별로 결과를 저장할 output 폴더를 생성하는 함수

    [동작 원리]
    1. 파일명에서 '.csv' 확장자를 제거하여 폴더명 생성
    2. os.path.join()으로 경로를 안전하게 결합
    3. os.makedirs()로 폴더 생성 (exist_ok=True: 이미 존재해도 에러 안 남)

    [os.path.join() 사용 이유]
    - Windows: 'output\\customers'
    - Mac/Linux: 'output/customers'
    운영체제에 맞는 경로 구분자를 자동으로 사용

    Args:
        file_name (str): CSV 파일명 (예: 'olist_customers_dataset.csv')

    Returns:
        str: 생성된 폴더 경로 (예: 'output/olist_customers_dataset')
    """
    # replace()로 '.csv' 문자열을 빈 문자열로 치환 (확장자 제거)
    folder_name = file_name.replace('.csv', '')

    # 경로 결합: OUTPUT_DIR + folder_name
    folder_path = os.path.join(OUTPUT_DIR, folder_name)

    # 폴더 생성 (exist_ok=True: 이미 존재하면 그냥 넘어감)
    os.makedirs(folder_path, exist_ok=True)

    return folder_path


# ==============================================================================
# EDA 분석 함수 1: 기본 통계 정보
# ==============================================================================

def eda_1_basic_statistics(df, output_folder, file_name):
    """
    EDA 1: 기본 통계 정보 분석

    데이터프레임의 기본적인 정보를 수집하고 저장합니다.
    - 행/열 개수
    - 컬럼명과 데이터 타입
    - 기술 통계량 (평균, 표준편차, 최소/최대값 등)
    - 메모리 사용량

    [주요 pandas 메서드 설명]

    1. len(df): 데이터프레임의 행 수 반환

    2. df.columns: 모든 컬럼명을 Index 객체로 반환

    3. df.dtypes: 각 컬럼의 데이터 타입 반환
       - int64: 정수형
       - float64: 실수형
       - object: 문자열 (또는 혼합 타입)
       - datetime64: 날짜/시간

    4. df.describe(include='all'): 기술 통계량 계산
       - count: 비결측치 개수
       - mean: 평균
       - std: 표준편차
       - min/max: 최소/최대값
       - 25%/50%/75%: 사분위수
       - include='all': 수치형 + 범주형 모두 포함

    5. df.memory_usage(deep=True): 메모리 사용량 (바이트)
       - deep=True: 문자열 등 객체 타입의 실제 메모리까지 계산

    Args:
        df (pd.DataFrame): 분석할 데이터프레임
        output_folder (str): 결과 저장 폴더 경로
        file_name (str): 원본 파일명 (결과 파일 제목에 사용)

    Returns:
        dict: 기본 통계 정보를 담은 딕셔너리
    """
    print(f"  [1/5] 기본 통계 정보 분석 중...")

    # --------------------------------------------------
    # 1단계: 기본 정보 수집
    # --------------------------------------------------
    stats = {
        '총 행 수': len(df),                    # 데이터 레코드 수
        '총 열 수': len(df.columns),            # 컬럼(변수) 수
        '컬럼 목록': list(df.columns),          # 컬럼명 리스트
        '데이터 타입': df.dtypes.to_dict()      # {컬럼명: 타입} 딕셔너리
    }

    # --------------------------------------------------
    # 2단계: 기술 통계량 계산 및 CSV 저장
    # --------------------------------------------------
    # describe()는 수치형 컬럼에 대해 기술 통계량을 계산
    # include='all'을 지정하면 범주형 컬럼도 포함 (unique, top, freq 등)
    # round(2)로 소수점 2자리까지만 표시
    describe_df = df.describe(include='all').round(2)

    # CSV로 저장
    # encoding='utf-8-sig': Excel에서 한글이 깨지지 않도록 BOM 추가
    describe_df.to_csv(
        os.path.join(output_folder, '1_basic_statistics.csv'),
        encoding='utf-8-sig'
    )

    # --------------------------------------------------
    # 3단계: 텍스트 형식의 데이터 정보 저장
    # --------------------------------------------------
    # with문: 파일을 자동으로 닫아주는 컨텍스트 매니저
    # 'w': 쓰기 모드 (write)
    with open(os.path.join(output_folder, '1_data_info.txt'), 'w', encoding='utf-8') as f:
        f.write(f"=== {file_name} 기본 정보 ===\n\n")

        # :, 포맷: 천 단위 구분자 (예: 99,441)
        f.write(f"총 행 수: {stats['총 행 수']:,}\n")
        f.write(f"총 열 수: {stats['총 열 수']}\n\n")

        # 각 컬럼의 이름과 타입 출력
        f.write("컬럼 목록:\n")
        for col in stats['컬럼 목록']:
            f.write(f"  - {col} ({df[col].dtype})\n")

        # 메모리 사용량 (바이트 → MB 변환)
        memory_mb = df.memory_usage(deep=True).sum() / 1024 / 1024
        f.write(f"\n메모리 사용량: {memory_mb:.2f} MB\n")

    return stats


# ==============================================================================
# EDA 분석 함수 2: 결측치 분석
# ==============================================================================

def eda_2_missing_values(df, output_folder, file_name):
    """
    EDA 2: 결측치(Missing Values) 분석

    데이터에서 누락된 값(NaN, None, 빈 값)을 찾아 분석합니다.
    결측치는 데이터 품질의 중요한 지표이며, 분석 전 처리가 필요합니다.

    [결측치란?]
    - 수집되지 않았거나 입력되지 않은 데이터
    - pandas에서는 NaN(Not a Number) 또는 None으로 표현
    - 예: 고객이 연락처를 입력하지 않은 경우

    [주요 pandas 메서드 설명]

    1. df.isnull(): 각 셀이 결측치인지 True/False로 반환
       예: df['age'].isnull() → [False, True, False, ...]

    2. df.isnull().sum(): 각 컬럼별 결측치 개수
       True = 1, False = 0으로 계산되어 합계 = 결측치 수

    [시각화: 수평 막대 그래프]
    - barh (bar horizontal): 가로 막대 그래프
    - 결측치가 있는 컬럼만 시각화
    - 비율(%)로 표시하여 심각도 파악 용이

    Args:
        df (pd.DataFrame): 분석할 데이터프레임
        output_folder (str): 결과 저장 폴더 경로
        file_name (str): 원본 파일명

    Returns:
        pd.DataFrame: 결측치 정보 데이터프레임
    """
    print(f"  [2/5] 결측치 분석 중...")

    # --------------------------------------------------
    # 1단계: 결측치 계산
    # --------------------------------------------------
    # 각 컬럼별 결측치 개수
    missing = df.isnull().sum()

    # 결측치 비율 계산 (백분율)
    # len(df)는 전체 행 수
    missing_pct = (missing / len(df) * 100).round(2)

    # --------------------------------------------------
    # 2단계: 결과를 데이터프레임으로 정리
    # --------------------------------------------------
    missing_df = pd.DataFrame({
        '결측치 수': missing,
        '결측치 비율(%)': missing_pct,
        '데이터 타입': df.dtypes
    })

    # 결측치 비율이 높은 순으로 정렬
    # ascending=False: 내림차순 (높은 값이 위로)
    missing_df = missing_df.sort_values('결측치 비율(%)', ascending=False)

    # CSV로 저장
    missing_df.to_csv(
        os.path.join(output_folder, '2_missing_values.csv'),
        encoding='utf-8-sig'
    )

    # --------------------------------------------------
    # 3단계: 시각화 (결측치가 있는 경우에만)
    # --------------------------------------------------
    # missing.sum() > 0: 전체 결측치가 1개라도 있으면 True
    if missing.sum() > 0:
        # Figure와 Axes 객체 생성
        # figsize=(가로, 세로) 인치 단위
        fig, ax = plt.subplots(figsize=(10, 6))

        # 결측치가 있는 컬럼만 필터링
        missing_data = missing_df[missing_df['결측치 수'] > 0]['결측치 비율(%)']

        if len(missing_data) > 0:
            # 수평 막대 그래프 (barh = bar horizontal)
            # color='coral': 산호색 (주황빛 빨강)
            missing_data.plot(kind='barh', ax=ax, color='coral')

            ax.set_xlabel('결측치 비율 (%)')
            ax.set_title(f'{file_name} - 결측치 분포')

            # tight_layout(): 그래프 요소들이 겹치지 않도록 자동 조정
            plt.tight_layout()

            # dpi=150: 해상도 (dots per inch), 높을수록 선명
            plt.savefig(os.path.join(output_folder, '2_missing_values.png'), dpi=150)

            # 메모리 해제를 위해 figure 닫기
            plt.close()

    return missing_df


# ==============================================================================
# EDA 분석 함수 3: 데이터 분포 시각화
# ==============================================================================

def eda_3_distribution(df, output_folder, file_name):
    """
    EDA 3: 수치형 데이터의 분포 시각화

    히스토그램을 사용하여 수치형 변수의 분포를 시각화합니다.
    데이터가 어떻게 분포되어 있는지 (정규분포, 편향 등) 파악할 수 있습니다.

    [히스토그램이란?]
    - 연속형 데이터를 구간(bin)으로 나누어 빈도를 막대로 표시
    - 데이터의 분포 형태, 중심 경향, 이상치 등을 파악

    [수치형 데이터 타입]
    - int64: 64비트 정수 (예: 나이, 수량)
    - float64: 64비트 실수 (예: 가격, 비율)

    [subplot 동적 생성]
    - 컬럼 수에 따라 그리드 크기를 자동으로 계산
    - 예: 5개 컬럼 → 2행 3열 그리드 (빈 칸 1개)

    Args:
        df (pd.DataFrame): 분석할 데이터프레임
        output_folder (str): 결과 저장 폴더 경로
        file_name (str): 원본 파일명

    Returns:
        list: 수치형 컬럼명 리스트
    """
    print(f"  [3/5] 데이터 분포 시각화 중...")

    # --------------------------------------------------
    # 1단계: 수치형 컬럼 추출
    # --------------------------------------------------
    # select_dtypes(): 특정 데이터 타입의 컬럼만 선택
    # include=['int64', 'float64']: 정수형과 실수형만 포함
    numeric_cols = df.select_dtypes(include=['int64', 'float64']).columns.tolist()

    # 수치형 컬럼이 있는 경우에만 시각화 수행
    if len(numeric_cols) > 0:
        # --------------------------------------------------
        # 2단계: subplot 그리드 크기 계산
        # --------------------------------------------------
        # n_cols: 열 수 (최대 3열)
        n_cols = min(3, len(numeric_cols))

        # n_rows: 행 수 (올림 나눗셈)
        # 예: 5개 컬럼, 3열 → (5 + 3 - 1) // 3 = 2행
        # 일반적인 올림 공식: (a + b - 1) // b
        n_rows = (len(numeric_cols) + n_cols - 1) // n_cols

        # --------------------------------------------------
        # 3단계: Figure와 Axes 생성
        # --------------------------------------------------
        # subplots(): 여러 개의 그래프를 하나의 figure에 배치
        # figsize: 전체 figure 크기 (가로: 5*열수, 세로: 4*행수)
        fig, axes = plt.subplots(n_rows, n_cols, figsize=(5*n_cols, 4*n_rows))

        # axes 객체 정규화 (1x1, 1xN, Nx1, NxM 모든 경우 처리)
        # 1x1인 경우: axes는 단일 Axes 객체 → 리스트로 변환
        # 그 외: 2D 배열을 1D로 평탄화 (flatten)
        if n_rows == 1 and n_cols == 1:
            axes = [axes]  # 단일 객체를 리스트로 감싸기
        else:
            # flatten(): 2D 배열을 1D로 변환
            # hasattr(): flatten 메서드가 있는지 확인 (안전한 처리)
            axes = axes.flatten() if hasattr(axes, 'flatten') else [axes]

        # --------------------------------------------------
        # 4단계: 각 컬럼별 히스토그램 그리기
        # --------------------------------------------------
        for idx, col in enumerate(numeric_cols):
            if idx < len(axes):  # axes 범위 내에서만
                ax = axes[idx]
                try:
                    # dropna(): 결측치 제거 후 히스토그램 생성
                    # bins=30: 30개의 구간으로 나눔
                    # edgecolor='white': 막대 테두리 흰색 (구분 명확)
                    df[col].dropna().hist(
                        bins=30,
                        ax=ax,
                        color='steelblue',  # 강철 파랑색
                        edgecolor='white'
                    )
                    ax.set_title(f'{col}', fontsize=10)
                    ax.set_xlabel('')
                except Exception:
                    # 에러 발생 시 텍스트로 표시
                    ax.text(0.5, 0.5, 'Cannot plot', ha='center', va='center')

        # --------------------------------------------------
        # 5단계: 빈 subplot 숨기기
        # --------------------------------------------------
        # 컬럼 수가 그리드 칸 수보다 적으면 빈 칸 발생
        # 예: 5개 컬럼, 2x3 그리드 → 마지막 1칸 빈 칸
        for idx in range(len(numeric_cols), len(axes)):
            axes[idx].set_visible(False)

        # --------------------------------------------------
        # 6단계: 저장
        # --------------------------------------------------
        # suptitle(): 전체 figure의 제목 (super title)
        # y=1.02: 제목을 약간 위로 이동 (그래프와 겹침 방지)
        plt.suptitle(f'{file_name} - 수치형 데이터 분포', fontsize=12, y=1.02)

        plt.tight_layout()

        # bbox_inches='tight': 여백 최소화하여 저장
        plt.savefig(
            os.path.join(output_folder, '3_distribution.png'),
            dpi=150,
            bbox_inches='tight'
        )
        plt.close()

    return numeric_cols


# ==============================================================================
# EDA 분석 함수 4: 상관관계 분석
# ==============================================================================

def eda_4_correlation(df, output_folder, file_name):
    """
    EDA 4: 상관관계 분석

    수치형 변수들 간의 상관관계를 계산하고 히트맵으로 시각화합니다.

    [상관관계(Correlation)란?]
    두 변수 간의 선형적 관계의 강도와 방향을 나타내는 통계량

    - 피어슨 상관계수 범위: -1 ~ +1
    - +1: 완벽한 양의 상관관계 (한 변수 증가 → 다른 변수도 증가)
    - -1: 완벽한 음의 상관관계 (한 변수 증가 → 다른 변수 감소)
    -  0: 상관관계 없음 (선형 관계 없음)

    [해석 기준 (일반적)]
    - |r| >= 0.7: 강한 상관관계
    - 0.4 <= |r| < 0.7: 중간 상관관계
    - |r| < 0.4: 약한 상관관계

    [히트맵(Heatmap)]
    - 행렬 형태의 데이터를 색상으로 표현하는 시각화
    - 상관계수의 크기를 색상 강도로 직관적으로 파악

    Args:
        df (pd.DataFrame): 분석할 데이터프레임
        output_folder (str): 결과 저장 폴더 경로
        file_name (str): 원본 파일명

    Returns:
        pd.DataFrame or None: 상관계수 행렬 (수치형 컬럼이 2개 미만이면 None)
    """
    print(f"  [4/5] 상관관계 분석 중...")

    # 수치형 컬럼 추출
    numeric_cols = df.select_dtypes(include=['int64', 'float64']).columns.tolist()

    # 상관관계 분석은 최소 2개의 수치형 변수가 필요
    if len(numeric_cols) >= 2:
        # --------------------------------------------------
        # 1단계: 상관계수 행렬 계산
        # --------------------------------------------------
        # corr(): 피어슨 상관계수 계산 (기본값)
        # 결과는 NxN 대칭 행렬 (대각선 = 1.0)
        corr_matrix = df[numeric_cols].corr().round(3)

        # CSV로 저장
        corr_matrix.to_csv(
            os.path.join(output_folder, '4_correlation.csv'),
            encoding='utf-8-sig'
        )

        # --------------------------------------------------
        # 2단계: 히트맵 시각화
        # --------------------------------------------------
        fig, ax = plt.subplots(figsize=(10, 8))

        # seaborn의 heatmap 함수
        # annot=True: 각 셀에 상관계수 값 표시
        # cmap='coolwarm': 색상 맵 (파랑-빨강 그라데이션)
        #   - 파랑: 음의 상관관계
        #   - 흰색: 상관관계 없음
        #   - 빨강: 양의 상관관계
        # center=0: 색상 중심값을 0으로 설정
        # fmt='.2f': 소수점 2자리 형식
        # square=True: 정사각형 셀
        sns.heatmap(
            corr_matrix,
            annot=True,           # 수치 표시
            cmap='coolwarm',      # 색상 팔레트
            center=0,             # 0을 중심으로 색상 분포
            ax=ax,
            fmt='.2f',            # 소수점 형식
            square=True           # 정사각형 셀
        )

        ax.set_title(f'{file_name} - 상관관계 히트맵')
        plt.tight_layout()
        plt.savefig(os.path.join(output_folder, '4_correlation.png'), dpi=150)
        plt.close()

        return corr_matrix
    else:
        # 수치형 컬럼이 2개 미만인 경우 텍스트 파일로 안내
        with open(os.path.join(output_folder, '4_correlation.txt'), 'w', encoding='utf-8') as f:
            f.write("수치형 컬럼이 2개 미만이어서 상관관계 분석을 수행할 수 없습니다.")
        return None


# ==============================================================================
# EDA 분석 함수 5: 범주형 데이터 분석
# ==============================================================================

def eda_5_categorical(df, output_folder, file_name):
    """
    EDA 5: 범주형 데이터 분석

    범주형(카테고리) 변수의 고유값 수와 빈도를 분석합니다.

    [범주형 데이터란?]
    - 유한한 개수의 카테고리로 구분되는 데이터
    - 예: 성별(남/여), 지역(서울/부산/...), 상품 카테고리
    - pandas에서는 'object' 타입으로 저장 (문자열)

    [분석 내용]
    1. 고유값 수 (nunique): 해당 컬럼에 몇 가지 종류의 값이 있는지
    2. 상위 10개 값: 가장 많이 나타나는 값들과 그 빈도

    [시각화 기준]
    - 고유값이 2~20개인 컬럼만 시각화 (너무 적거나 많으면 부적합)
    - 최대 4개 컬럼까지 표시

    Args:
        df (pd.DataFrame): 분석할 데이터프레임
        output_folder (str): 결과 저장 폴더 경로
        file_name (str): 원본 파일명

    Returns:
        dict: 범주형 분석 결과 딕셔너리
    """
    print(f"  [5/5] 범주형 데이터 분석 중...")

    # 'object' 타입 컬럼 추출 (문자열/범주형)
    categorical_cols = df.select_dtypes(include=['object']).columns.tolist()

    results = {}

    if len(categorical_cols) > 0:
        # --------------------------------------------------
        # 1단계: 텍스트 파일로 분석 결과 저장
        # --------------------------------------------------
        with open(os.path.join(output_folder, '5_categorical_analysis.txt'), 'w', encoding='utf-8') as f:
            f.write(f"=== {file_name} 범주형 데이터 분석 ===\n\n")

            for col in categorical_cols:
                # value_counts(): 각 값의 빈도를 내림차순으로 반환
                # 예: {'서울': 100, '부산': 80, '대구': 50, ...}
                value_counts = df[col].value_counts()

                # nunique(): 고유값 개수 (Null 제외)
                unique_count = df[col].nunique()

                f.write(f"## {col}\n")
                f.write(f"고유값 수: {unique_count:,}\n")
                f.write(f"상위 10개 값:\n")

                # .head(10): 상위 10개만 선택
                # .items(): (값, 빈도) 쌍으로 순회
                for val, count in value_counts.head(10).items():
                    pct = count / len(df) * 100  # 비율 계산
                    f.write(f"  - {val}: {count:,} ({pct:.2f}%)\n")
                f.write("\n")

                # 결과 딕셔너리에 저장
                results[col] = {
                    'unique_count': unique_count,
                    'top_values': value_counts.head(10).to_dict()
                }

        # --------------------------------------------------
        # 2단계: 시각화 (적절한 고유값 수를 가진 컬럼만)
        # --------------------------------------------------
        # 고유값이 2~20개인 컬럼만 시각화 대상
        # - 2개 미만: 의미 없음 (예: 모두 같은 값)
        # - 20개 초과: 막대가 너무 많아 가독성 떨어짐
        plot_cols = [col for col in categorical_cols
                     if 2 <= df[col].nunique() <= 20][:4]  # 최대 4개

        if len(plot_cols) > 0:
            n_cols = min(2, len(plot_cols))
            n_rows = (len(plot_cols) + n_cols - 1) // n_cols

            fig, axes = plt.subplots(n_rows, n_cols, figsize=(6*n_cols, 4*n_rows))

            # axes 정규화
            if n_rows == 1 and n_cols == 1:
                axes = [axes]
            else:
                axes = axes.flatten() if hasattr(axes, 'flatten') else [axes]

            for idx, col in enumerate(plot_cols):
                if idx < len(axes):
                    ax = axes[idx]

                    # 상위 10개 값의 막대 그래프
                    value_counts = df[col].value_counts().head(10)
                    value_counts.plot(kind='bar', ax=ax, color='teal')  # 청록색

                    ax.set_title(f'{col}', fontsize=10)
                    ax.set_xlabel('')

                    # x축 레이블 45도 회전 (긴 텍스트 겹침 방지)
                    ax.tick_params(axis='x', rotation=45)

            # 빈 subplot 숨기기
            for idx in range(len(plot_cols), len(axes)):
                axes[idx].set_visible(False)

            plt.suptitle(f'{file_name} - 범주형 데이터 분포', fontsize=12, y=1.02)
            plt.tight_layout()
            plt.savefig(
                os.path.join(output_folder, '5_categorical.png'),
                dpi=150,
                bbox_inches='tight'
            )
            plt.close()
    else:
        # 범주형 컬럼이 없는 경우
        with open(os.path.join(output_folder, '5_categorical_analysis.txt'), 'w', encoding='utf-8') as f:
            f.write("범주형 컬럼이 없습니다.")

    return results


# ==============================================================================
# 파일별 EDA 실행 함수
# ==============================================================================

def run_eda_for_file(file_name):
    """
    단일 CSV 파일에 대해 5가지 EDA를 모두 수행하는 함수

    [실행 흐름]
    1. CSV 파일 로드 (pandas read_csv)
    2. 결과 저장 폴더 생성
    3. 5가지 EDA 함수 순차 실행
    4. 모든 결과를 딕셔너리로 반환

    Args:
        file_name (str): 분석할 CSV 파일명

    Returns:
        dict: 모든 EDA 결과를 담은 딕셔너리
            - file_name: 파일명
            - basic_stats: 기본 통계
            - missing_values: 결측치 정보
            - distribution_cols: 수치형 컬럼 목록
            - correlation: 상관계수 행렬
            - categorical: 범주형 분석 결과
    """
    # 구분선과 현재 파일명 출력
    print(f"\n{'='*60}")
    print(f"분석 중: {file_name}")
    print(f"{'='*60}")

    # --------------------------------------------------
    # 1단계: 데이터 로드
    # --------------------------------------------------
    # os.path.join()으로 경로 결합
    file_path = os.path.join(DATASET_DIR, file_name)

    # pd.read_csv(): CSV 파일을 DataFrame으로 로드
    # 자동으로 첫 행을 헤더(컬럼명)으로 인식
    df = pd.read_csv(file_path)

    # --------------------------------------------------
    # 2단계: output 폴더 생성
    # --------------------------------------------------
    output_folder = create_output_folder(file_name)

    # --------------------------------------------------
    # 3단계: 5가지 EDA 순차 수행
    # --------------------------------------------------
    results = {
        'file_name': file_name,
        'basic_stats': eda_1_basic_statistics(df, output_folder, file_name),
        'missing_values': eda_2_missing_values(df, output_folder, file_name),
        'distribution_cols': eda_3_distribution(df, output_folder, file_name),
        'correlation': eda_4_correlation(df, output_folder, file_name),
        'categorical': eda_5_categorical(df, output_folder, file_name)
    }

    print(f"  완료! 결과 저장 위치: {output_folder}")

    return results


# ==============================================================================
# 메인 실행 함수
# ==============================================================================

def main():
    """
    메인 실행 함수

    [실행 흐름]
    1. dataset 폴더에서 모든 CSV 파일 목록 가져오기
    2. 각 파일에 대해 run_eda_for_file() 실행
    3. 모든 결과를 딕셔너리에 모아서 반환

    Returns:
        dict: {파일명: EDA결과} 형태의 딕셔너리
    """
    print("="*60)
    print("Olist Dataset EDA 분석 시작")
    print("="*60)

    # --------------------------------------------------
    # 1단계: CSV 파일 목록 가져오기
    # --------------------------------------------------
    csv_files = get_csv_files()
    print(f"\n총 {len(csv_files)}개의 CSV 파일 발견")

    # --------------------------------------------------
    # 2단계: 각 파일에 대해 EDA 수행
    # --------------------------------------------------
    all_results = {}  # 전체 결과를 저장할 딕셔너리

    for file_name in csv_files:
        results = run_eda_for_file(file_name)
        all_results[file_name] = results

    # --------------------------------------------------
    # 3단계: 완료 메시지
    # --------------------------------------------------
    print("\n" + "="*60)
    print("모든 EDA 분석 완료!")
    print(f"결과 저장 위치: {OUTPUT_DIR}/")
    print("="*60)

    return all_results


# ==============================================================================
# 스크립트 진입점
# ==============================================================================

# [if __name__ == "__main__": 패턴 설명]
#
# __name__: Python 인터프리터가 자동으로 설정하는 특수 변수
# - 직접 실행될 때: __name__ == "__main__"
# - import될 때: __name__ == "모듈명"
#
# 이 패턴을 사용하면:
# 1. python eda_analysis.py로 직접 실행 → main() 실행됨
# 2. from eda_analysis import main으로 import → main() 실행 안 됨
#
# 이를 통해 스크립트를 직접 실행할 수도 있고,
# 다른 스크립트에서 함수만 import해서 사용할 수도 있음

if __name__ == "__main__":
    main()
