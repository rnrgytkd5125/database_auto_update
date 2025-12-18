"""
폴더 구조 분류 스크립트
- 폴더 구조를 읽어서 대분류/소분류를 자동으로 엑셀 파일로 정리
- 폴더 안의 엑셀 파일들도 함께 분류
"""

import os
import pandas as pd
from datetime import datetime
from pathlib import Path

# ==================== 설정 부분 ====================
# 분류할 폴더 경로 (예: "백업 시작/대분류통합" 폴더)
ROOT_FOLDER = r"C:\Users\assembly\Desktop\백업 시작\대분류통합"

# 결과 저장 경로
OUTPUT_FILE = r"C:\Users\assembly\Desktop\분류표.xlsx"
# ==================== 설정 부분 ====================


def scan_folder_structure(root_path):
    """
    폴더 구조를 스캔하여 대분류/소분류 정보 추출

    폴더 구조 예시:
    대분류통합/
    ├── 행정조직/           <- 대분류
    │   ├── 교장단/         <- 소분류
    │   │   └── 파일.xlsx
    │   ├── 군청간부/       <- 소분류
    │   │   └── 파일.xlsx
    │   └── 이장단/         <- 소분류
    │       └── 파일.xlsx
    └── 경제단체/           <- 대분류
        ├── 상공회의소/     <- 소분류
        └── 농협/           <- 소분류
    """

    results = []

    if not os.path.exists(root_path):
        print(f"❌ 경로가 존재하지 않습니다: {root_path}")
        return results

    print(f"📂 폴더 스캔 중: {root_path}")
    print("=" * 60)

    # 첫 번째 레벨: 대분류
    for major_category in os.listdir(root_path):
        major_path = os.path.join(root_path, major_category)

        if not os.path.isdir(major_path):
            continue

        # 숨김 폴더 제외
        if major_category.startswith('.'):
            continue

        print(f"\n📁 대분류: {major_category}")

        # 두 번째 레벨: 소분류
        minor_count = 0
        for minor_category in os.listdir(major_path):
            minor_path = os.path.join(major_path, minor_category)

            if not os.path.isdir(minor_path):
                # 대분류 폴더에 직접 있는 파일도 처리
                if minor_category.endswith(('.xlsx', '.xls', '.csv')):
                    if not minor_category.startswith('~'):
                        file_name = os.path.splitext(minor_category)[0]
                        results.append({
                            '대분류': major_category,
                            '소분류': file_name,
                            '파일경로': os.path.join(major_path, minor_category),
                            '파일수': 1
                        })
                        print(f"    └── 📄 {file_name}")
                        minor_count += 1
                continue

            # 숨김 폴더 제외
            if minor_category.startswith('.'):
                continue

            # 소분류 폴더 내 파일 수 카운트
            file_count = count_excel_files(minor_path)

            results.append({
                '대분류': major_category,
                '소분류': minor_category,
                '파일경로': minor_path,
                '파일수': file_count
            })

            print(f"    └── 📂 {minor_category} (파일 {file_count}개)")
            minor_count += 1

        if minor_count == 0:
            # 대분류만 있고 소분류가 없는 경우
            results.append({
                '대분류': major_category,
                '소분류': '',
                '파일경로': major_path,
                '파일수': count_excel_files(major_path)
            })

    return results


def count_excel_files(folder_path):
    """폴더 내 엑셀 파일 수 카운트"""
    count = 0
    for root, dirs, files in os.walk(folder_path):
        for file in files:
            if file.endswith(('.xlsx', '.xls', '.csv')):
                if not file.startswith('~'):
                    count += 1
    return count


def get_files_in_category(root_path):
    """
    각 소분류 폴더 내의 파일 목록까지 상세하게 추출
    """
    results = []

    if not os.path.exists(root_path):
        return results

    # 첫 번째 레벨: 대분류
    for major_category in os.listdir(root_path):
        major_path = os.path.join(root_path, major_category)

        if not os.path.isdir(major_path) or major_category.startswith('.'):
            continue

        # 두 번째 레벨: 소분류
        for minor_category in os.listdir(major_path):
            minor_path = os.path.join(major_path, minor_category)

            if not os.path.isdir(minor_path):
                # 대분류에 직접 있는 파일
                if minor_category.endswith(('.xlsx', '.xls', '.csv')):
                    if not minor_category.startswith('~'):
                        results.append({
                            '대분류': major_category,
                            '소분류': '',
                            '파일명': minor_category,
                            '파일경로': os.path.join(major_path, minor_category)
                        })
                continue

            if minor_category.startswith('.'):
                continue

            # 소분류 폴더 내 파일들
            for root, dirs, files in os.walk(minor_path):
                for file in files:
                    if file.endswith(('.xlsx', '.xls', '.csv')):
                        if not file.startswith('~'):
                            results.append({
                                '대분류': major_category,
                                '소분류': minor_category,
                                '파일명': file,
                                '파일경로': os.path.join(root, file)
                            })

    return results


def create_classification_excel(root_path, output_path):
    """
    분류표 엑셀 파일 생성 (여러 시트)
    """

    print("=" * 60)
    print(" 폴더 구조 분류 → 엑셀 파일 생성")
    print("=" * 60)

    # 1. 분류 요약 (대분류-소분류)
    summary_data = scan_folder_structure(root_path)

    # 2. 파일 상세 목록
    file_data = get_files_in_category(root_path)

    if not summary_data and not file_data:
        print("\n❌ 분류할 데이터가 없습니다.")
        return

    # DataFrame 생성
    df_summary = pd.DataFrame(summary_data)
    df_files = pd.DataFrame(file_data)

    # 엑셀 파일로 저장 (여러 시트)
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:

        # 시트 1: 분류 요약
        if not df_summary.empty:
            df_summary.to_excel(writer, sheet_name='분류요약', index=False)

        # 시트 2: 파일 상세 목록
        if not df_files.empty:
            df_files.to_excel(writer, sheet_name='파일목록', index=False)

        # 시트 3: 대분류별 통계
        if not df_summary.empty:
            stats = df_summary.groupby('대분류').agg({
                '소분류': 'count',
                '파일수': 'sum'
            }).reset_index()
            stats.columns = ['대분류', '소분류 개수', '총 파일수']
            stats.to_excel(writer, sheet_name='통계', index=False)

    print("\n" + "=" * 60)
    print(" ✅ 분류표 생성 완료!")
    print("=" * 60)
    print(f"\n  📊 결과:")
    print(f"    • 대분류 수: {df_summary['대분류'].nunique()}")
    print(f"    • 소분류 수: {len(df_summary)}")
    print(f"    • 총 파일 수: {len(df_files)}")
    print(f"\n  📁 저장 위치: {output_path}")
    print("=" * 60)

    return df_summary, df_files


def main():
    """메인 함수"""

    # 설정 확인
    print(f"\n📂 스캔 대상 폴더: {ROOT_FOLDER}")
    print(f"📄 결과 저장 위치: {OUTPUT_FILE}")

    # 분류표 생성
    create_classification_excel(ROOT_FOLDER, OUTPUT_FILE)


if __name__ == "__main__":
    main()
