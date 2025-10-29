#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
엑셀 데이터 분석 스크립트
제주 지도 마커 데이터를 엑셀에서 읽어 분석하고 JSON으로 변환합니다.
"""

import pandas as pd
import json
import sys
from pathlib import Path


class ExcelDataAnalyzer:
    """엑셀 데이터를 분석하고 변환하는 클래스"""

    def __init__(self, excel_file):
        """
        Args:
            excel_file: 분석할 엑셀 파일 경로
        """
        self.excel_file = excel_file
        self.df = None
        self.analysis_results = {}

    def load_data(self):
        """엑셀 파일 로드"""
        try:
            self.df = pd.read_excel(self.excel_file)
            print(f"✓ 데이터 로드 완료: {len(self.df)}개 행")
            return True
        except FileNotFoundError:
            print(f"✗ 파일을 찾을 수 없습니다: {self.excel_file}")
            return False
        except Exception as e:
            print(f"✗ 데이터 로드 실패: {e}")
            return False

    def analyze_data(self):
        """데이터 기본 분석"""
        if self.df is None:
            print("✗ 먼저 데이터를 로드해주세요.")
            return

        print("\n=== 데이터 분석 결과 ===")

        # 기본 정보
        print(f"\n1. 기본 정보:")
        print(f"   - 총 행 수: {len(self.df)}")
        print(f"   - 총 열 수: {len(self.df.columns)}")
        print(f"   - 열 이름: {', '.join(self.df.columns)}")

        # 결측값 확인
        print(f"\n2. 결측값 현황:")
        missing = self.df.isnull().sum()
        for col, count in missing.items():
            if count > 0:
                print(f"   - {col}: {count}개 ({count/len(self.df)*100:.1f}%)")

        # 데이터 타입
        print(f"\n3. 데이터 타입:")
        for col, dtype in self.df.dtypes.items():
            print(f"   - {col}: {dtype}")

        # 샘플 데이터 (처음 5행)
        print(f"\n4. 샘플 데이터 (처음 5행):")
        print(self.df.head())

        # 통계 정보 (숫자형 열)
        if len(self.df.select_dtypes(include=['number']).columns) > 0:
            print(f"\n5. 통계 정보:")
            print(self.df.describe())

        self.analysis_results = {
            'total_rows': len(self.df),
            'total_columns': len(self.df.columns),
            'columns': list(self.df.columns),
            'missing_values': missing.to_dict(),
            'data_types': self.df.dtypes.astype(str).to_dict()
        }

    def validate_location_data(self):
        """위치 데이터 유효성 검증"""
        print("\n=== 위치 데이터 검증 ===")

        # 필수 열 확인 (여러 가능한 열 이름 지원)
        name_cols = ['이름', 'name', '명칭', '장소명', '위치명']
        lat_cols = ['위도', 'latitude', 'lat', 'y']
        lon_cols = ['경도', 'longitude', 'lon', 'lng', 'x']

        name_col = next((col for col in self.df.columns if col.lower() in [c.lower() for c in name_cols]), None)
        lat_col = next((col for col in self.df.columns if col.lower() in [c.lower() for c in lat_cols]), None)
        lon_col = next((col for col in self.df.columns if col.lower() in [c.lower() for c in lon_cols]), None)

        if not all([name_col, lat_col, lon_col]):
            print("✗ 필수 열을 찾을 수 없습니다.")
            print(f"   필요한 열: 이름/name, 위도/latitude, 경도/longitude")
            print(f"   현재 열: {', '.join(self.df.columns)}")
            return False

        print(f"✓ 필수 열 확인 완료:")
        print(f"   - 이름 열: {name_col}")
        print(f"   - 위도 열: {lat_col}")
        print(f"   - 경도 열: {lon_col}")

        # 위도/경도 범위 확인 (제주도 범위)
        # 제주도: 위도 33.1~33.6, 경도 126.1~126.9
        valid_lat = self.df[lat_col].between(33.0, 34.0)
        valid_lon = self.df[lon_col].between(126.0, 127.0)

        invalid_count = len(self.df[~(valid_lat & valid_lon)])
        if invalid_count > 0:
            print(f"\n⚠ 제주도 범위를 벗어난 좌표: {invalid_count}개")
            print(self.df[~(valid_lat & valid_lon)][[name_col, lat_col, lon_col]])

        return True, name_col, lat_col, lon_col

    def convert_to_json(self, output_file='locations.json'):
        """데이터를 JSON 형식으로 변환"""
        validation = self.validate_location_data()
        if not validation or validation[0] is False:
            return False

        _, name_col, lat_col, lon_col = validation

        # 추가 정보 열 찾기
        info_cols = [col for col in self.df.columns
                     if col not in [name_col, lat_col, lon_col]]

        locations = []
        for _, row in self.df.iterrows():
            location = {
                'name': str(row[name_col]),
                'longitude': float(row[lon_col]),
                'latitude': float(row[lat_col])
            }

            # 추가 정보가 있으면 포함
            for col in info_cols:
                if pd.notna(row[col]):
                    location[col] = str(row[col])

            locations.append(location)

        # JSON 파일로 저장
        with open(output_file, 'w', encoding='utf-8') as f:
            json.dump(locations, f, ensure_ascii=False, indent=2)

        print(f"\n✓ JSON 변환 완료: {output_file}")
        print(f"  총 {len(locations)}개 위치 데이터 변환됨")

        return locations

    def convert_to_js_array(self, output_file='locations.js'):
        """JavaScript 배열 형식으로 변환"""
        validation = self.validate_location_data()
        if not validation or validation[0] is False:
            return False

        _, name_col, lat_col, lon_col = validation

        # JavaScript 배열 생성
        js_content = "const locations = [\n"

        for _, row in self.df.iterrows():
            name = str(row[name_col]).replace('"', '\\"')
            lon = float(row[lon_col])
            lat = float(row[lat_col])
            js_content += f'  ["{name}", {lon}, {lat}],\n'

        js_content += "];\n"

        # 파일로 저장
        with open(output_file, 'w', encoding='utf-8') as f:
            f.write(js_content)

        print(f"✓ JavaScript 배열 변환 완료: {output_file}")

        return True


def main():
    """메인 함수"""
    print("=" * 50)
    print("제주 지도 엑셀 데이터 분석기")
    print("=" * 50)

    # 파일 경로 확인
    if len(sys.argv) < 2:
        print("\n사용법: python analyze_excel.py <엑셀파일.xlsx>")
        print("\n예시:")
        print("  python analyze_excel.py data.xlsx")
        print("  python analyze_excel.py locations.xlsx")
        return

    excel_file = sys.argv[1]

    # 분석기 초기화
    analyzer = ExcelDataAnalyzer(excel_file)

    # 데이터 로드
    if not analyzer.load_data():
        return

    # 데이터 분석
    analyzer.analyze_data()

    # JSON 변환
    print("\n" + "=" * 50)
    analyzer.convert_to_json('locations.json')

    # JavaScript 배열 변환
    print("\n" + "=" * 50)
    analyzer.convert_to_js_array('locations.js')

    print("\n" + "=" * 50)
    print("분석 완료!")
    print("=" * 50)


if __name__ == '__main__':
    main()
