"""
전체 EDA 분석 및 PPT 생성 실행 스크립트

=============================================================================
이 스크립트의 목적
=============================================================================
다른 PC에서 바로 실행할 수 있도록 모든 분석 과정을 통합한 스크립트입니다.
하나의 명령어로 EDA 분석부터 PPT 생성까지 전체 파이프라인을 실행합니다.

실행 순서:
1. 필수 패키지 설치 확인
2. EDA 분석 실행 (eda_analysis.py)
3. PPT 보고서 생성 (create_ppt.py)

=============================================================================
사용법 (다른 PC에서 재현하기)
=============================================================================
1. Python 설치 확인 (3.8 이상 권장)
   python --version

2. 가상환경 생성 및 활성화
   python -m venv venv
   Windows: venv\\Scripts\\activate
   Mac/Linux: source venv/bin/activate

3. 의존성 설치
   pip install -r requirements.txt

4. 스크립트 실행
   python run_all.py

=============================================================================
프로젝트 구조
=============================================================================
project2/
├── dataset/                    # 원본 데이터 (CSV 파일들)
├── output/                     # 분석 결과 출력 폴더
│   ├── <dataset_name>/         # 각 데이터셋별 EDA 결과
│   │   ├── 1_basic_statistics.csv
│   │   ├── 2_missing_values.png
│   │   ├── 3_distribution.png
│   │   ├── 4_correlation.png
│   │   └── 5_categorical.png
│   └── Olist_EDA_Analysis_Report.pptx  # 최종 PPT 보고서
├── eda_analysis.py             # EDA 분석 스크립트
├── create_ppt.py               # PPT 생성 스크립트
├── customer_behavior_analysis.py  # 고객 행동 분석
├── create_behavior_ppt.py      # 고객 행동 PPT 생성
├── run_all.py                  # 통합 실행 스크립트 (이 파일)
├── requirements.txt            # 패키지 의존성 목록
└── setup_and_run.bat          # Windows 일괄 실행 배치 파일

=============================================================================
"""

# =============================================================================
# 라이브러리 임포트
# =============================================================================
import subprocess  # 외부 프로세스 실행 (이 스크립트에서는 미사용이나 확장성 고려)
import sys         # Python 인터프리터 관련 기능 (sys.exit 등)
import os          # 운영체제 관련 기능 (환경변수, 경로 등)


# =============================================================================
# check_dependencies 함수
# =============================================================================
def check_dependencies():
    """
    필수 패키지가 설치되어 있는지 확인합니다.

    Returns:
    --------
    bool
        모든 패키지가 설치되어 있으면 True, 하나라도 없으면 False

    동작 방식:
    ---------
    1. 필수 패키지 목록을 정의
    2. 각 패키지에 대해 __import__ 시도
    3. ImportError 발생 시 missing 리스트에 추가
    4. missing이 비어있지 않으면 False 반환

    __import__ 함수 설명:
    --------------------
    Python의 내장 함수로, 문자열로 된 모듈 이름을 동적으로 import합니다.
    - 일반 import: import pandas
    - 동적 import: __import__('pandas')

    두 방식의 차이:
    - 일반 import는 모듈을 현재 네임스페이스에 바인딩
    - __import__는 모듈 객체를 반환하거나 ImportError 발생

    여기서는 설치 여부만 확인하면 되므로 __import__가 적합합니다.
    """
    # -------------------------------------------------------------------------
    # 필수 패키지 목록
    # -------------------------------------------------------------------------
    # 주의: 패키지 설치명과 import명이 다를 수 있음
    # - python-pptx → import pptx
    # - scikit-learn → import sklearn
    required = [
        'pandas',       # 데이터 분석 (import pandas as pd)
        'matplotlib',   # 시각화 (import matplotlib.pyplot as plt)
        'seaborn',      # 통계 시각화 (import seaborn as sns)
        'pptx',         # PPT 생성 (from pptx import Presentation)
                        # 설치명: python-pptx, import명: pptx
        'openpyxl'      # Excel 파일 처리 (pandas의 to_excel에서 사용)
    ]

    # 누락된 패키지를 저장할 리스트
    missing = []

    # -------------------------------------------------------------------------
    # 각 패키지 설치 여부 확인
    # -------------------------------------------------------------------------
    for package in required:
        try:
            # 패키지 import 시도
            __import__(package)
            # 성공하면 아무 일도 안 함 (패키지가 설치되어 있음)
        except ImportError:
            # import 실패 = 패키지가 설치되지 않음
            missing.append(package)

    # -------------------------------------------------------------------------
    # 결과 처리
    # -------------------------------------------------------------------------
    if missing:
        # 누락된 패키지가 있으면 사용자에게 알림
        print(f"Missing packages: {missing}")
        print("Please run: pip install -r requirements.txt")
        return False  # 의존성 검사 실패

    return True  # 모든 패키지가 설치되어 있음


# =============================================================================
# main 함수
# =============================================================================
def main():
    """
    전체 EDA 분석 및 PPT 생성 파이프라인을 실행하는 메인 함수입니다.

    실행 순서:
    ---------
    1. 헤더 출력 (프로그램 시작 알림)
    2. 의존성 확인 (필수 패키지 설치 여부)
    3. EDA 분석 실행 (eda_analysis.py의 main 함수)
    4. PPT 생성 (create_ppt.py의 create_presentation 함수)
    5. 완료 메시지 및 출력 파일 위치 안내

    에러 처리:
    ---------
    - 의존성 검사 실패 시 sys.exit(1)로 프로그램 종료
    - exit(1)은 비정상 종료를 의미 (0은 정상 종료)

    모듈 import 방식:
    ----------------
    함수 내부에서 import하는 이유:
    1. 의존성 검사 후 import → 더 명확한 에러 메시지 제공
    2. 필요한 시점에 로드 → 메모리 효율성
    3. 순환 import 문제 방지

    예시:
    from eda_analysis import main as run_eda
    - eda_analysis 모듈에서 main 함수를 가져옴
    - as run_eda로 이름 변경 (현재 스크립트의 main과 충돌 방지)
    """
    # -------------------------------------------------------------------------
    # 프로그램 시작 헤더
    # -------------------------------------------------------------------------
    # "="*60은 "="를 60번 반복한 문자열 생성
    # 시각적으로 섹션을 구분하는 역할
    print("="*60)
    print("Olist Dataset EDA & PPT Generation")
    print("="*60)

    # -------------------------------------------------------------------------
    # 의존성 확인
    # -------------------------------------------------------------------------
    if not check_dependencies():
        # 필수 패키지가 없으면 프로그램 종료
        # sys.exit(1): 비정상 종료 (exit code 1)
        # - exit code 0: 정상 종료
        # - exit code 1 이상: 오류로 인한 종료
        # 이 exit code는 배치 스크립트나 CI/CD에서 활용됨
        sys.exit(1)

    # -------------------------------------------------------------------------
    # Step 1: EDA 분석 실행
    # -------------------------------------------------------------------------
    print("\n[Step 1] Running EDA Analysis...")
    print("-"*40)

    # eda_analysis 모듈에서 main 함수를 import
    # as run_eda: 현재 파일의 main()과 이름 충돌 방지
    from eda_analysis import main as run_eda

    # EDA 분석 실행
    # 이 함수는 다음을 수행:
    # 1. dataset 폴더의 모든 CSV 파일 탐색
    # 2. 각 파일에 대해 5가지 EDA 분석 수행
    # 3. 결과를 output/<dataset_name>/ 폴더에 저장
    run_eda()

    # -------------------------------------------------------------------------
    # Step 2: PPT 생성
    # -------------------------------------------------------------------------
    print("\n[Step 2] Creating PPT Report...")
    print("-"*40)

    # create_ppt 모듈에서 create_presentation 함수를 import
    from create_ppt import create_presentation

    # PPT 생성 실행
    # 이 함수는 다음을 수행:
    # 1. 빈 PowerPoint 프레젠테이션 생성
    # 2. 제목, 개요, 각 데이터셋별, 요약 슬라이드 추가
    # 3. output/Olist_EDA_Analysis_Report.pptx로 저장
    create_presentation()

    # -------------------------------------------------------------------------
    # 완료 메시지
    # -------------------------------------------------------------------------
    print("\n" + "="*60)
    print("All tasks completed successfully!")
    print("="*60)

    # 출력 파일 위치 안내
    # 사용자가 결과물을 쉽게 찾을 수 있도록 경로 안내
    print("\nOutput files:")
    print("  - EDA Results: output/<dataset_name>/")
    print("  - PPT Report: output/Olist_EDA_Analysis_Report.pptx")


# =============================================================================
# 스크립트 진입점
# =============================================================================
if __name__ == "__main__":
    """
    이 파일이 직접 실행될 때만 main() 호출

    __name__ 변수 동작:
    - python run_all.py 실행 시: __name__ == "__main__" (True)
    - import run_all 시: __name__ == "run_all" (False)

    이 패턴의 장점:
    1. 스크립트 직접 실행 가능
    2. 다른 파일에서 함수만 import 가능
    3. 테스트 용이성

    예시:
    - 직접 실행: python run_all.py → main() 실행됨
    - import 사용: from run_all import check_dependencies
                   → main() 실행 안됨, 함수만 import
    """
    main()
