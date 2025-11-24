"""
신성범의원실 통합데이터파일 자동화 업데이트 스크립트
- 중복된 사람의 소분류를 병합
- 같은 사람이 여러 단체에 속한 경우 모든 소분류 보존
"""

import pandas as pd
import numpy as np
import os
import re
import shutil
from pathlib import Path
from datetime import datetime
import warnings
import logging
from tqdm import tqdm
import json

warnings.filterwarnings('ignore')

# ==================== 수정 필요한 설정 부분 ====================
DATA_FILES_PATH = r"C:\Users\assembly\Desktop\새 폴더 (5)" #데이터파일이 있는 위치
MASTER_FILE_PATH = r"C:\Users\assembly\Desktop\통합 문서1.xlsx" #통합데이터 업데이트할 위치
OUTPUT_FILE_PATH = r"C:\Users\assembly\Desktop\통합 문서1.xlsx" #통합데이터 업데이트할 위치
BACKUP_FOLDER = r"C:\Users\assembly\Desktop\backup" # 백업을 필요할 경우, 위치 설정, 필요 X, 위에꺼랑 동일.
LOG_FOLDER = r"C:\Users\assembly\Desktop\logs"
# ==================== 수정 필요한 설정 부분 ====================

BATCH_SIZE = 30 #파일개수 제한(30개 이하의 파일 구동)
VALID_DISTRICTS = ['거창', '산청', '합천', '함양']

COLUMN_MAPPING = {
    '고유번호': '고유번호', '번호': '고유번호', 'ID': '고유번호', 'No': '고유번호', 'NO': '고유번호', '일련번호': '고유번호',
    '이름': '이름', '성명': '이름', '대표자': '이름', '대표': '이름', '대표자명': '이름', '회원명': '이름', '회원성명': '이름',
    '전화번호': '전화번호', '연락처': '전화번호', '휴대폰': '전화번호', '핸드폰': '전화번호', '전화': '전화번호', 
    '휴대전화': '전화번호', '휴대폰번호': '전화번호', '핸드폰번호': '전화번호',
    '생년월일': '생년월일', '생일': '생년월일', '출생일': '생년월일', '생년': '생년월일',
    '주소': '자택주소', '자택주소': '자택주소', '집주소': '자택주소', '거주지': '자택주소', '거주지주소': '자택주소', '현주소': '자택주소',
    '회사주소': '회사주소', '직장주소': '회사주소', '사업장주소': '회사주소', '사업장': '회사주소',
    '직업': '직업', '직종': '직업', '직책': '직업', '소속': '직업',
    '당원여부': '당원여부', '당원': '당원여부', '당적': '당원여부',
    '비고': '비고', '메모': '비고', '참고': '비고', '특이사항': '비고', '비고사항': '비고'
}

class VoterDatabaseIntegrator:
    """유권자 데이터베이스 통합 클래스"""
    
    def __init__(self):
        self.setup_logging()
        self.stats = {
            'files_processed': 0,
            'files_failed': 0,
            'total_records_read': 0,
            'duplicates_merged': 0,
            'errors': [],
            'initial_count': 0,
            'file_details': []
        }
        
    def setup_logging(self):
        """로그 설정"""
        os.makedirs(LOG_FOLDER, exist_ok=True)
        log_filename = datetime.now().strftime("integration_%Y%m%d_%H%M%S.log")
        log_path = os.path.join(LOG_FOLDER, log_filename)
        
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(log_path, encoding='utf-8'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
        
    def backup_master_file(self):
        """기존 통합파일 백업"""
        if os.path.exists(MASTER_FILE_PATH):
            os.makedirs(BACKUP_FOLDER, exist_ok=True)
            backup_name = datetime.now().strftime("backup_%Y%m%d_%H%M%S.xlsx")
            backup_path = os.path.join(BACKUP_FOLDER, backup_name)
            shutil.copy2(MASTER_FILE_PATH, backup_path)
            self.logger.info(f"백업 생성: {backup_path}")
            
    def format_phone_number(self, phone):
        """전화번호 형식 통일"""
        if pd.isna(phone) or phone == '':
            return None
        
        phone_str = re.sub(r'[^0-9]', '', str(phone))
        
        if len(phone_str) == 11 and phone_str.startswith('010'):
            return f"{phone_str[:3]}-{phone_str[3:7]}-{phone_str[7:]}"
        elif len(phone_str) == 10 and phone_str.startswith('10'):
            return f"0{phone_str[:2]}-{phone_str[2:6]}-{phone_str[6:]}"
        
        return phone
    
    def extract_subcategory(self, filename):
        """파일명에서 소분류 추출"""
        name = os.path.splitext(os.path.basename(filename))[0]
        name = re.sub(r'^\d{2,4}[-_]?\d{2}[-_]?\d{2}[-_]?', '', name)
        name = re.sub(r'^\d{6,8}[-_]?', '', name)
        name = re.sub(r'\(\d{2,4}년?\)', '', name)
        name = re.sub(r'\[\d{2,4}년?\]', '', name)
        name = name.replace('_', ' ')
        name = re.sub(r'\s+', ' ', name)
        name = name.strip(' -_')
        return name
    
    def extract_district(self, address=None, filename=None):
        """지역구 추출"""
        if address and not pd.isna(address):
            address_str = str(address)
            for district in VALID_DISTRICTS:
                if district in address_str:
                    return district
        
        if filename:
            for district in VALID_DISTRICTS:
                if district in filename:
                    return district
        
        return None
    
    def read_data_file(self, file_path):
        """데이터 파일 읽기"""
        ext = os.path.splitext(file_path)[1].lower()
        
        try:
            if ext in ['.xlsx', '.xls']:
                return pd.read_excel(file_path)
            elif ext == '.csv':
                for encoding in ['utf-8', 'cp949', 'euc-kr', 'latin1']:
                    try:
                        return pd.read_csv(file_path, encoding=encoding)
                    except:
                        continue
                raise Exception("CSV 파일 인코딩을 판별할 수 없습니다.")
            else:
                raise Exception(f"지원하지 않는 파일 형식: {ext}")
        except Exception as e:
            self.logger.error(f"파일 읽기 실패 ({file_path}): {e}")
            self.stats['errors'].append({
                'file': os.path.basename(file_path),
                'error': str(e)
            })
            return None
    
    def process_single_file(self, file_path):
        """개별 파일 처리"""
        filename = os.path.basename(file_path)
        
        # 임시 파일 제외
        if filename.startswith('~') or filename.startswith('~$'):
            self.logger.info(f"임시 파일 건너뜀: {filename}")
            return pd.DataFrame()
        
        # 파일 읽기
        df = self.read_data_file(file_path)
        if df is None or df.empty:
            self.stats['files_failed'] += 1
            return pd.DataFrame()
        
        raw_count = len(df)
        
        # 소분류 추출
        subcategory = self.extract_subcategory(filename)
        file_district = self.extract_district(filename=filename)
        
        processed_records = []
        
        for _, row in df.iterrows():
            record = {col: None for col in [
                '고유번호', '이름', '전화번호', '생년월일', '지역구',
                '대분류', '소분류', '자택주소', '회사주소', '직업',
                '당원여부', '비고'
            ]}
            
            record['소분류'] = subcategory
            
            for col in df.columns:
                col_upper = str(col).strip().upper()
                col_clean = str(col).strip()
                
                for original, standard in COLUMN_MAPPING.items():
                    if original.upper() == col_upper or original == col_clean:
                        value = row.get(col)
                        if pd.notna(value) and str(value).strip():
                            record[standard] = value
                        break
            
            if record['전화번호']:
                record['전화번호'] = self.format_phone_number(record['전화번호'])
            
            if not record['지역구']:
                record['지역구'] = self.extract_district(
                    address=record['자택주소'],
                    filename=filename
                ) or file_district
            
            if record['이름']:
                processed_records.append(record)
        
        processed_count = len(processed_records)
        
        # 파일별 상세 정보 저장
        file_info = {
            'filename': filename,
            'raw_rows': raw_count,
            'processed_rows': processed_count,
            'subcategory': subcategory
        }
        self.stats['file_details'].append(file_info)
        
        print(f"  📄 {filename[:50]:50} | 원본: {raw_count:3}행 → 처리: {processed_count:3}명 ({subcategory})")
        
        self.stats['files_processed'] += 1
        self.stats['total_records_read'] += processed_count
        
        return pd.DataFrame(processed_records)
    
    def merge_duplicates_keep_categories(self, df):
        """중복 병합 - 소분류를 결합"""
        if df.empty:
            return df
        
        self.logger.info("중복 병합 중 (소분류 통합)...")
        
        before_count = len(df)
        
        # 병합 키 생성 (전화번호 우선, 없으면 이름)
        def create_key(row):
            phone = str(row['전화번호']).strip() if pd.notna(row['전화번호']) else ''
            name = str(row['이름']).strip() if pd.notna(row['이름']) else ''
            
            if phone:
                return f"PHONE_{phone}"
            elif name:
                return f"NAME_{name}"
            else:
                return None
        
        df['merge_key'] = df.apply(create_key, axis=1)
        
        # None 키 제거
        df = df[df['merge_key'].notna()].copy()
        
        merged_records = []
        grouped = df.groupby('merge_key')
        
        print(f"\n  📊 중복 병합:")
        print(f"    • 병합 전 총 레코드: {before_count:,}개")
        print(f"    • 고유한 사람: {len(grouped):,}명")
        
        for key, group in grouped:
            if len(group) == 1:
                # 중복 없음 - 그대로 사용
                record = group.iloc[0].to_dict()
            else:
                # 중복 있음 - 병합
                record = group.iloc[0].to_dict()
                
                # 소분류 병합 (중요!)
                subcategories = []
                for subcat in group['소분류'].dropna():
                    subcat_str = str(subcat).strip()
                    if subcat_str and subcat_str not in subcategories:
                        subcategories.append(subcat_str)
                
                if subcategories:
                    record['소분류'] = '; '.join(subcategories)
                
                # 다른 필드는 첫 번째 비어있지 않은 값 사용
                for col in ['고유번호', '생년월일', '지역구', '대분류', 
                           '자택주소', '회사주소', '직업', '당원여부']:
                    if pd.isna(record[col]) or not str(record[col]).strip():
                        for val in group[col].dropna():
                            if val and str(val).strip():
                                record[col] = val
                                break
                
                # 비고 병합
                remarks = []
                for remark in group['비고'].dropna():
                    remark_str = str(remark).strip()
                    if remark_str and remark_str not in remarks:
                        remarks.append(remark_str)
                if remarks:
                    record['비고'] = '; '.join(remarks)
                
                self.stats['duplicates_merged'] += len(group) - 1
            
            # merge_key 제거 후 추가
            if 'merge_key' in record:
                del record['merge_key']
            
            merged_records.append(record)
        
        result_df = pd.DataFrame(merged_records)
        
        after_count = len(result_df)
        
        print(f"    • 병합 후 최종: {after_count:,}명")
        print(f"    • 병합된 중복: {self.stats['duplicates_merged']:,}건")
        
        return result_df
    
    def assign_unique_ids(self, df):
        """고유번호 할당"""
        for idx, row in df.iterrows():
            if pd.isna(row['고유번호']) or not str(row['고유번호']).strip():
                df.at[idx, '고유번호'] = f"SB{idx+1:06d}"
        return df
    
    def get_excel_files(self, directory):
        """디렉토리에서 엑셀 파일 목록 가져오기"""
        excel_files = []
        for root, dirs, files in os.walk(directory):
            for file in files:
                if file.startswith('~') or file.startswith('~$'):
                    continue
                
                if file.endswith(('.xlsx', '.xls', '.csv')):
                    file_path = os.path.join(root, file)
                    excel_files.append(file_path)
        
        self.logger.info(f"총 {len(excel_files)}개 파일 발견")
        return excel_files
    
    def run(self):
        """메인 실행 함수"""
        print("=" * 100)
        print(" 신성범의원실 통합데이터파일 자동화 업데이트")
        print(" (중복 병합 버전 - 소분류 통합)")
        print("=" * 100)
        
        start_time = datetime.now()
        
        self.backup_master_file()
        
        if os.path.exists(MASTER_FILE_PATH):
            self.logger.info(f"기존 통합파일 로드: {MASTER_FILE_PATH}")
            master_df = pd.read_excel(MASTER_FILE_PATH, engine='openpyxl')
            self.stats['initial_count'] = len(master_df)
            print(f"\n  📁 기존 통합 파일: {self.stats['initial_count']:,}명")
        else:
            self.logger.info("새 통합파일 생성")
            master_df = pd.DataFrame(columns=[
                '고유번호', '이름', '전화번호', '생년월일', '지역구',
                '대분류', '소분류', '자택주소', '회사주소', '직업',
                '당원여부', '비고'
            ])
            self.stats['initial_count'] = 0
            print(f"\n  📁 새 통합 파일 생성")
        
        data_files = self.get_excel_files(DATA_FILES_PATH)
        total_files = len(data_files)
        
        if total_files == 0:
            self.logger.error(f"처리할 파일이 없습니다: {DATA_FILES_PATH}")
            return
        
        print(f"\n  📂 처리할 파일: {total_files}개")
        print(f"\n{'='*100}")
        print(f"  파일별 처리 현황:")
        print(f"{'='*100}")
        
        all_new_data = []
        
        for i, file_path in enumerate(data_files, 1):
            print(f"  [{i:2}/{total_files}] ", end="")
            df = self.process_single_file(file_path)
            if not df.empty:
                all_new_data.append(df)
        
        print(f"\n{'='*100}")
        
        if all_new_data:
            self.logger.info("데이터 결합 중...")
            new_data_df = pd.concat(all_new_data, ignore_index=True)
            
            print(f"\n  📊 데이터 통합:")
            print(f"    • 기존 레코드: {len(master_df):,}명")
            print(f"    • 새로 읽은 레코드: {len(new_data_df):,}명 (총 {total_files}개 파일)")
            
            # 기존 + 새 데이터 결합
            combined_df = pd.concat([master_df, new_data_df], ignore_index=True)
            print(f"    • 결합 후 총: {len(combined_df):,}명")
            
            # 중복 병합 (소분류 통합!)
            final_df = self.merge_duplicates_keep_categories(combined_df)
            
            self.logger.info("고유번호 할당 중...")
            final_df = self.assign_unique_ids(final_df)
            
            actual_added = len(final_df) - self.stats['initial_count']
            
            # 결과 저장
            self.logger.info(f"결과 저장: {OUTPUT_FILE_PATH}")
            
            try:
                final_df.to_excel(OUTPUT_FILE_PATH, index=False, engine='openpyxl')
                OUTPUT_FILE_PATH_ACTUAL = OUTPUT_FILE_PATH
            except PermissionError:
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                backup_path = OUTPUT_FILE_PATH.replace('.xlsx', f'_{timestamp}.xlsx')
                final_df.to_excel(backup_path, index=False, engine='openpyxl')
                print(f"\n⚠️ 원본 파일이 열려있어 다른 이름으로 저장: {backup_path}")
                OUTPUT_FILE_PATH_ACTUAL = backup_path
            
            elapsed_time = datetime.now() - start_time
            
            print("\n" + "=" * 100)
            print(" ✅ 처리 완료!")
            print("=" * 100)
            print(f"  ⏱️  처리 시간: {elapsed_time}")
            print(f"  📊 파일 통계: 성공 {self.stats['files_processed']}/{total_files}, 실패 {self.stats['files_failed']}")
            print(f"\n  📈 최종 결과:")
            print(f"    • 기존 레코드: {self.stats['initial_count']:,}명")
            print(f"    • 파일에서 읽은 총 레코드: {self.stats['total_records_read']:,}명")
            print(f"    • 중복 병합: {self.stats['duplicates_merged']:,}건")
            print(f"    • 실제 추가된 인원: {actual_added:,}명")
            print(f"    • 최종 통합 인원: {len(final_df):,}명")
            
            print(f"\n  📍 지역구별 분포:")
            district_counts = final_df['지역구'].value_counts()
            for district, count in district_counts.items():
                if pd.notna(district):
                    print(f"    • {district}: {count:,}명")
            
            # 소분류별 통계
            print(f"\n  🏷️  소분류 현황 (상위 10개):")
            # 소분류를 세미콜론으로 분리해서 카운트
            all_subcats = []
            for subcats in final_df['소분류'].dropna():
                for subcat in str(subcats).split(';'):
                    subcat = subcat.strip()
                    if subcat:
                        all_subcats.append(subcat)
            
            from collections import Counter
            subcat_counts = Counter(all_subcats)
            for subcat, count in subcat_counts.most_common(10):
                print(f"    • {subcat}: {count:,}명")
            
            # 상세 로그 저장
            detail_file = os.path.join(LOG_FOLDER, f"file_details_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json")
            with open(detail_file, 'w', encoding='utf-8') as f:
                json.dump(self.stats['file_details'], f, ensure_ascii=False, indent=2)
            print(f"\n  📝 파일별 상세 로그: {detail_file}")
            
            if self.stats['errors']:
                error_file = os.path.join(LOG_FOLDER, "errors.json")
                with open(error_file, 'w', encoding='utf-8') as f:
                    json.dump(self.stats['errors'], f, ensure_ascii=False, indent=2)
                print(f"  ⚠️ 에러 로그: {error_file}")
            
            print(f"\n  ✅ 저장 위치: {OUTPUT_FILE_PATH_ACTUAL}")
            print("=" * 100)
            
        else:
            self.logger.error("처리된 데이터가 없습니다.")

def main():
    """메인 함수"""
    try:
        from tqdm import tqdm
    except ImportError:
        print("tqdm 라이브러리를 설치해주세요: pip install tqdm")
        return
    
    try:
        integrator = VoterDatabaseIntegrator()
        integrator.run()
    except Exception as e:
        print(f"\n❌ 오류 발생: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()
