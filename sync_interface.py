#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
KHC-케어챗 인터페이스 자동 구성 프로그램
엑셀 파일에서 신규 인터페이스를 탐지하고 config.json에 자동 추가
"""

import json
import os
import re
import sys
import argparse
from datetime import datetime
from typing import Dict, List, Set, Tuple, Any
import pandas as pd


def natural_sort_key(s: str) -> list:
    """자연스러운 정렬을 위한 키 함수 (H_1, H_2, ..., H_10, H_11, ...)"""
    return [int(text) if text.isdigit() else text.lower() 
            for text in re.split('([0-9]+)', s)]


class InterfaceSyncManager:
    """인터페이스 동기화 관리 클래스"""
    
    def __init__(self, excel_path: str = "config.xlsx", json_path: str = "config.json"):
        self.excel_path = excel_path
        self.json_path = json_path
        self.config_data = None
        self.excel_file = None
        
    def load_config_json(self) -> Dict:
        """config.json 파일 로드"""
        print(f" {self.json_path} 파일 로드 중...")
        with open(self.json_path, "r", encoding="utf-8") as f:
            self.config_data = json.load(f)
        print(f"✅ config.json 로드 완료")
        return self.config_data
    
    def get_existing_h_codes(self) -> Set[str]:
        """config.json에 이미 등록된 H코드 목록 추출"""
        if not self.config_data:
            self.load_config_json()
        
        # H_로 시작하는 키만 추출
        request_section = self.config_data.get("request", {})
        request_codes = set([k for k in request_section.keys() if k.startswith("H_")])
        print(f" 기존 등록된 인터페이스: {len(request_codes)}개")
        print(f"   예시: {list(sorted(request_codes))[:5]}")
        return request_codes
    
    def get_excel_h_codes(self) -> List[str]:
        """엑셀 파일의 H코드 시트 목록 추출"""
        print(f"\n {self.excel_path} 파일 분석 중...")
        self.excel_file = pd.ExcelFile(self.excel_path)
        
        # H-로 시작하는 시트만 필터링 (H-14(구) 같은 것은 제외)
        h_sheets = [
            sheet for sheet in self.excel_file.sheet_names 
            if re.match(r'^H-\d+$', sheet)
        ]
        
        print(f"✅ 엑셀에서 발견된 H코드 시트: {len(h_sheets)}개")
        print(f"   범위: {h_sheets[0] if h_sheets else 'N/A'} ~ {h_sheets[-1] if h_sheets else 'N/A'}")
        return h_sheets
    
    def find_new_interfaces(self) -> List[str]:
        """신규 인터페이스 탐지"""
        existing_codes = self.get_existing_h_codes()
        excel_sheets = self.get_excel_h_codes()
        
        # H-01 → H_01 형식으로 변환하여 비교
        new_sheets = []
        for sheet in excel_sheets:
            normalized = sheet.replace("-", "_")
            if normalized not in existing_codes:
                new_sheets.append(sheet)
        
        print(f"\n🆕 신규 인터페이스 발견: {len(new_sheets)}개")
        if new_sheets:
            print(f"   목록: {', '.join(new_sheets)}")
        return new_sheets
    
    def select_interfaces(self, new_interfaces: List[str]) -> List[str]:
        """사용자가 추가할 인터페이스 선택"""
        if not new_interfaces:
            print("\n⚠️ 추가 가능한 신규 인터페이스가 없습니다.")
            return []
        
        print("\n" + "="*60)
        print("추가할 인터페이스 선택")
        print()
        
        # 인터페이스 목록 번호와 함께 출력
        print("\n신규 인터페이스 목록:")
        for i, interface in enumerate(new_interfaces, 1):
            print(f"  [{i:2d}] {interface}")
        
        print("\n선택 방법:")
        print("  • 번호로 선택: 1,2,3 또는 1-5")
        print("  • 이름으로 선택: H-100,H-101")
        print("  • 전체 선택: all 또는 a")
        print("  • 취소: q 또는 quit")
        print()
        
        user_input = input("선택 (예: 1,2,3): ").strip()
        
        # 종료
        if user_input.lower() in ['q', 'quit', 'cancel', '']:
            print("❌ 취소되었습니다.")
            return []
        
        # 전체 선택
        if user_input.lower() in ['all', 'a']:
            print(f"✅ 전체 {len(new_interfaces)}개 선택됨")
            return new_interfaces
        
        selected = []
        
        # 입력 파싱
        parts = [p.strip() for p in user_input.split(',')]
        
        for part in parts:
            # 범위 선택 (1-5)
            if '-' in part and part[0].isdigit():
                try:
                    start, end = part.split('-')
                    start_idx = int(start) - 1
                    end_idx = int(end)
                    selected.extend(new_interfaces[start_idx:end_idx])
                except (ValueError, IndexError) as e:
                    print(f"⚠️ 잘못된 범위: {part}")
                    continue
            # 숫자 선택
            elif part.isdigit():
                idx = int(part) - 1
                if 0 <= idx < len(new_interfaces):
                    selected.append(new_interfaces[idx])
                else:
                    print(f"⚠️ 잘못된 번호: {part}")
            # H-코드로 직접 입력
            elif part.startswith('H-') or part.startswith('H_'):
                h_code = part.replace('_', '-')
                if h_code in new_interfaces:
                    selected.append(h_code)
                else:
                    print(f"⚠️ 존재하지 않는 인터페이스: {part}")
        
        # 중복 제거
        selected = list(dict.fromkeys(selected))
        
        if selected:
            print(f"✅ {len(selected)}개 선택됨: {', '.join(selected)}")
        else:
            print("❌ 유효한 선택이 없습니다.")
        
        return selected
    
    def parse_excel_sheet(self, sheet_name: str) -> Tuple[Dict, Dict]:
        """엑셀 시트에서 Request/Response 구조 파싱"""
        print(f"\n {sheet_name} 시트 파싱 중...")
        
        try:
            df = pd.read_excel(self.excel_file, sheet_name=sheet_name, header=None)
            
            # 인터페이스목록 시트에서 URL과 연계방식(methodType) 가져오기
            url_path, method_type = self._get_interface_info_from_list(sheet_name)
            
            # 요청(Request) 및 응답(Response) 섹션 찾기
            request_data = self._parse_request_section(df, sheet_name, url_path, method_type)
            response_data = self._parse_response_section(df, sheet_name)
            
            print(f"{sheet_name} 파싱 완료")
            return request_data, response_data
            
        except Exception as e:
            print(f"❌ {sheet_name} 파싱 실패: {e}")
            return None, None
    
    def _get_interface_info_from_list(self, sheet_name: str) -> Tuple[str, str]:
        """인터페이스목록 시트에서 URL과 연계방식(methodType) 가져오기"""
        try:
            # 인터페이스목록 시트 읽기
            df_list = pd.read_excel(self.excel_file, sheet_name='인터페이스목록', header=None)
            
            # C열(index 2)이 sheet_name과 일치하는 행 찾기
            for idx, row in df_list.iterrows():
                if pd.notna(row.iloc[2]) and str(row.iloc[2]).strip() == sheet_name:
                    # E열(index 4)에서 URL 가져오기
                    url = f"/api/dfd/v1/{sheet_name.lower().replace('-', '_')}"  # 기본값
                    method_type = "GET"  # 기본값
                    
                    if pd.notna(row.iloc[4]):
                        url = str(row.iloc[4]).strip()
                        # {baseURL} 제거
                        url = url.replace('{baseURL}', '')
                    
                    # D열(index 3)에서 연계방식 가져오기
                    if pd.notna(row.iloc[3]):
                        method = str(row.iloc[3]).strip().upper()
                        if method in ['GET', 'POST', 'PUT', 'DELETE', 'PATCH']:
                            method_type = method
                    
                    print(f"    URL: {url}")
                    print(f"    Method: {method_type}")
                    return url, method_type
        except Exception as e:
            print(f"   ⚠️ 인터페이스 정보 조회 실패: {e}")
        
        # 실패시 기본값 반환
        return f"/api/dfd/v1/{sheet_name.lower().replace('-', '_')}", "GET"
    
    def _parse_request_section(self, df: pd.DataFrame, sheet_name: str, url_path: str = None, method_type: str = "GET") -> Dict:
        """요청(Request) 섹션 파싱"""
        request_structure = {
            "methodType": method_type,
            "subPath": url_path if url_path else f"/api/dfd/v1/{sheet_name.lower().replace('-', '_')}",
            "parameter": {}
        }
        
        # "요청" 또는 "Request" 키워드가 있는 행 찾기
        request_row_idx = None
        for idx, row in df.iterrows():
            row_str = ' '.join([str(cell) for cell in row if pd.notna(cell)])
            if '요청' in row_str and 'Request' in row_str:
                request_row_idx = idx
                break
        
        if request_row_idx is None:
            print(f"   ⚠️ 요청 섹션을 찾을 수 없습니다. 기본 구조 사용")
            return request_structure
        
        # methodType과 subPath 찾기
        for idx in range(max(0, request_row_idx - 10), min(len(df), request_row_idx + 5)):
            row = df.iloc[idx]
            for cell in row:
                if pd.notna(cell):
                    cell_str = str(cell).strip()
                    # Method 찾기
                    if any(method in cell_str.upper() for method in ['GET', 'POST', 'PUT', 'DELETE']):
                        for method in ['GET', 'POST', 'PUT', 'DELETE']:
                            if method in cell_str.upper():
                                request_structure["methodType"] = method
                                break
                    # URL 경로 찾기
                    if '/api/' in cell_str:
                        request_structure["subPath"] = cell_str
        
        # 파라미터 테이블 파싱 - 헤더 행 찾기 (순번 | 구분 | 필드명...)
        header_row = None
        for idx in range(request_row_idx, min(len(df), request_row_idx + 5)):
            row = df.iloc[idx]
            row_str = ' '.join([str(cell) for cell in row if pd.notna(cell)])
            if '순번' in row_str and '구분' in row_str and '필드명' in row_str:
                header_row = idx
                break
        
        if header_row is None:
            print(f"   ⚠️ 요청 파라미터 테이블 헤더를 찾을 수 없습니다.")
            return request_structure
        
        # 헤더 구조 파악 (어느 컬럼에 무엇이 있는지)
        header_row_data = df.iloc[header_row]
        next_row_data = df.iloc[header_row + 1] if header_row + 1 < len(df) else None
        
        # 컬럼 인덱스 찾기
        col_gubun = None  # 구분
        col_field_kor = None  # 한글명
        col_field_eng = None  # 영문명
        col_type = None  # 데이터 타입
        
        for i, cell in enumerate(header_row_data):
            if pd.notna(cell):
                cell_str = str(cell).strip()
                # 첫 번째로 발견된 것만 사용 (구분자 등 제외)
                if col_gubun is None and cell_str == '구분':
                    col_gubun = i
                elif col_type is None and ('데이터' in cell_str or '타입' in cell_str):
                    col_type = i
        
        # 다음 행에서 한글명/영문명 찾기
        if next_row_data is not None:
            for i, cell in enumerate(next_row_data):
                if pd.notna(cell):
                    cell_str = str(cell).strip()
                    if col_field_kor is None and '한글명' in cell_str:
                        col_field_kor = i
                    elif col_field_eng is None and '영문명' in cell_str:
                        col_field_eng = i
        
        # 파라미터 데이터 파싱 시작 (헤더 다음다음 행부터)
        start_row = header_row + 2
        
        # 계층 구조를 추적하는 스택: [(depth, field_name, parent_ref)]
        parent_stack = []
        base_depth = col_field_eng  # 기본 depth (최상위 필드의 컬럼 위치)
        
        for idx in range(start_row, min(len(df), start_row + 100)):
            row = df.iloc[idx]
            
            # 빈 행이면 건너뛰기
            if row.isna().all():
                continue
            
            # 구분이 "Param"인 행만 처리
            gubun = None
            if col_gubun is not None and pd.notna(row.iloc[col_gubun]):
                gubun = str(row.iloc[col_gubun]).strip()
                if gubun != 'Param':
                    continue
            
            # "응답" 섹션 시작이면 중단 (구분이 Param이 아닌 경우만)
            if not gubun or gubun != 'Param':
                row_str = ' '.join([str(cell) for cell in row if pd.notna(cell)])
                if '응답' in row_str and 'Response' in row_str:
                    break
            
            # 영문명이 어느 컬럼에 있는지 찾기 (depth 결정)
            param_name = None
            param_depth = None
            
            # 여러 컬럼을 순회하며 영문명 찾기
            for i in range(base_depth, min(10, len(row))):
                if pd.notna(row.iloc[i]):
                    candidate = str(row.iloc[i]).strip()
                    if re.match(r'^[a-zA-Z_][a-zA-Z0-9_]*$', candidate) and len(candidate) > 1:
                        param_name = candidate
                        param_depth = i
                        break
            
            # 유효한 필드명이 없으면 건너뛰기
            if not param_name or param_depth is None:
                continue
            
            # 특수 키워드 제외
            if param_name.lower() in ['header', 'body', 'param']:
                continue
            
            # 한글명 추출
            param_alias = None
            if col_field_kor is not None and pd.notna(row.iloc[col_field_kor]):
                param_alias = str(row.iloc[col_field_kor]).strip()
            
            # 데이터 타입 추출
            param_type = "String"
            if col_type is not None and pd.notna(row.iloc[col_type]):
                type_str = str(row.iloc[col_type]).strip()
                param_type = self._normalize_data_type(type_str)
            
            # 스택에서 현재 depth보다 깊거나 같은 항목 제거
            while parent_stack and parent_stack[-1][0] >= param_depth:
                parent_stack.pop()
            
            # 필드 정의 생성
            field_def = {
                "dataType": param_type,
                "split": False,
                "alias": param_name
            }
            
            # List나 Object 타입이면 attribute 추가
            if param_type in ["list", "Object"]:
                field_def["attribute"] = {}
            
            # 부모가 있으면 부모의 attribute에 추가
            if parent_stack:
                parent_depth, parent_name, parent_ref = parent_stack[-1]
                
                # 부모에 attribute가 없으면 추가
                if "attribute" not in parent_ref:
                    parent_ref["attribute"] = {}
                
                parent_ref["attribute"][param_name] = field_def
                
                # 현재 필드를 스택에 추가 (자식이 있을 수 있음)
                parent_stack.append((param_depth, param_name, field_def))
            else:
                # 최상위 필드로 추가
                request_structure["parameter"][param_name] = field_def
                
                # 현재 필드를 스택에 추가
                parent_stack.append((param_depth, param_name, field_def))
        
        print(f"    요청 파라미터: {len(request_structure['parameter'])}개")
        return request_structure
    
    def _parse_response_section(self, df: pd.DataFrame, sheet_name: str) -> Dict:
        """응답(Response) 섹션 파싱"""
        response_structure = {
            "success": {
                "succeed": {
                    "dataType": "String",
                    "split": False,
                    "alias": "succeed"
                }
            },
            "error": {
                "dataType": "default",
                "split": False,
                "alias": "error",
                "attribute": {
                    "err_cd": {
                        "dataType": "String",
                        "split": False,
                        "alias": "err_cd"
                    },
                    "err_msg": {
                        "dataType": "String",
                        "split": False,
                        "alias": "err_msg"
                    }
                }
            },
            "data": {
                "dataType": "string",  # 소문자로 변경
                "split": False,
                "alias": "data",
                "attribute": {}
            }
        }
        
        # "응답(Response) 인터페이스 항목 (정상 응답시)" 섹션 찾기
        response_row_idx = None
        for idx, row in df.iterrows():
            row_str = ' '.join([str(cell) for cell in row if pd.notna(cell)])
            if '응답' in row_str and 'Response' in row_str and '정상' in row_str:
                response_row_idx = idx
                break
        
        # 정상 응답 섹션이 없으면 일반 응답 섹션 찾기
        if response_row_idx is None:
            for idx, row in df.iterrows():
                row_str = ' '.join([str(cell) for cell in row if pd.notna(cell)])
                if '응답' in row_str and 'Response' in row_str:
                    response_row_idx = idx
                    break
        
        if response_row_idx is None:
            print(f"   ⚠️ 응답 섹션을 찾을 수 없습니다. 기본 구조 사용")
            return response_structure
        
        # 응답 테이블 헤더 찾기 (순번 | 구분 | 필드명...)
        header_row = None
        for idx in range(response_row_idx, min(len(df), response_row_idx + 5)):
            row = df.iloc[idx]
            row_str = ' '.join([str(cell) for cell in row if pd.notna(cell)])
            if '순번' in row_str and '구분' in row_str and '필드명' in row_str:
                header_row = idx
                break
        
        if header_row is None:
            print(f"   ⚠️ 응답 테이블 헤더를 찾을 수 없습니다.")
            return response_structure
        
        # 헤더 구조 파악
        header_row_data = df.iloc[header_row]
        next_row_data = df.iloc[header_row + 1] if header_row + 1 < len(df) else None
        
        # 컬럼 인덱스 찾기
        col_gubun = None  # 구분
        col_field_kor = None  # 한글명
        col_field_eng = None  # 영문명
        col_type = None  # 데이터 타입
        
        for i, cell in enumerate(header_row_data):
            if pd.notna(cell):
                cell_str = str(cell).strip()
                # 첫 번째로 발견된 것만 사용 (구분자 등 제외)
                if col_gubun is None and cell_str == '구분':
                    col_gubun = i
                elif col_type is None and ('데이터' in cell_str or '타입' in cell_str):
                    col_type = i
        
        # 다음 행에서 한글명/영문명 찾기
        if next_row_data is not None:
            for i, cell in enumerate(next_row_data):
                if pd.notna(cell):
                    cell_str = str(cell).strip()
                    if col_field_kor is None and '한글명' in cell_str:
                        col_field_kor = i
                    elif col_field_eng is None and '영문명' in cell_str:
                        col_field_eng = i
        
        # 응답 데이터 파싱 시작 (헤더 다음다음 행부터)
        start_row = header_row + 2
        
        # 계층 구조를 추적하는 스택: [(depth, field_name, parent_ref)]
        parent_stack = []
        base_depth = col_field_eng  # 기본 depth (최상위 필드의 컬럼 위치)
        
        # data 필드의 타입을 먼저 확인
        data_type = "String"  # 기본값
        for idx in range(start_row, min(len(df), start_row + 500)):
            row = df.iloc[idx]
            if row.isna().all():
                continue
            
            # "data" 필드 찾기
            for i in range(base_depth, min(10, len(row))):
                if pd.notna(row.iloc[i]):
                    candidate = str(row.iloc[i]).strip()
                    if candidate == 'data':
                        # data의 타입 확인
                        if col_type is not None and pd.notna(row.iloc[col_type]):
                            type_str = str(row.iloc[col_type]).strip()
                            normalized_type = self._normalize_data_type(type_str)
                            # list면 list, 나머지는 String
                            if normalized_type == "list":
                                data_type = "list"
                            else:
                                data_type = "String"
                        break
            
            # data 필드를 찾았으면 루프 종료
            if data_type != "String" or idx > start_row + 10:
                break
        
        # data 필드의 타입 설정
        response_structure["data"]["dataType"] = data_type
        
        # 이제 실제 필드 파싱
        for idx in range(start_row, min(len(df), start_row + 500)):
            row = df.iloc[idx]
            
            # 빈 행이면 건너뛰기
            if row.isna().all():
                continue
            
            # 구분 확인
            gubun = None
            if col_gubun is not None and pd.notna(row.iloc[col_gubun]):
                gubun = str(row.iloc[col_gubun]).strip()
            
            # Body만 처리 (Header, Param 제외)
            # 참고: Response 섹션에서는 Body만 유효
            if gubun and gubun != 'Body':
                continue
            
            # 다음 섹션 시작이면 중단 (구분이 Body가 아닌 경우만)
            # "참고치" 같은 필드명에 "참고"가 포함될 수 있으므로 gubun 체크 후 확인
            if not gubun or gubun != 'Body':
                row_str = ' '.join([str(cell) for cell in row if pd.notna(cell)])
                if any(keyword in row_str for keyword in ['비고', '참고', 'Note', '예시', 'Sample']):
                    break
            
            # 영문명이 어느 컬럼에 있는지 찾기 (depth 결정)
            field_name = None
            field_depth = None
            
            # 여러 컬럼을 순회하며 영문명 찾기
            for i in range(base_depth, min(10, len(row))):
                if pd.notna(row.iloc[i]):
                    candidate = str(row.iloc[i]).strip()
                    if re.match(r'^[a-zA-Z_][a-zA-Z0-9_]*$', candidate) and len(candidate) > 1:
                        field_name = candidate
                        field_depth = i
                        break
            
            # 유효한 필드명이 없으면 건너뛰기
            if not field_name or field_depth is None:
                continue
            
            # 한글명 추출
            field_alias = None
            if col_field_kor is not None and pd.notna(row.iloc[col_field_kor]):
                field_alias = str(row.iloc[col_field_kor]).strip()
            
            # 데이터 타입 추출
            field_type = "String"
            if col_type is not None and pd.notna(row.iloc[col_type]):
                type_str = str(row.iloc[col_type]).strip()
                field_type = self._normalize_data_type(type_str)
            
            # 특정 필드는 건너뛰기
            if field_name in ['succeed', 'err_cd', 'err_msg', 'error', 'data']:
                continue
            
            # 스택에서 현재 depth보다 깊거나 같은 항목 제거
            while parent_stack and parent_stack[-1][0] >= field_depth:
                parent_stack.pop()
            
            # 필드 정의 생성
            field_def = {
                "dataType": field_type,
                "split": False,
                "alias": field_name
            }
            
            # List나 Object 타입이면 attribute 추가
            if field_type in ["list", "Object"]:
                field_def["attribute"] = {}
            
            # 부모가 있으면 부모의 attribute에 추가
            if parent_stack:
                parent_depth, parent_name, parent_ref = parent_stack[-1]
                
                # 부모에 attribute가 없으면 추가
                if "attribute" not in parent_ref:
                    parent_ref["attribute"] = {}
                
                parent_ref["attribute"][field_name] = field_def
                
                # 현재 필드를 스택에 추가 (자식이 있을 수 있음)
                parent_stack.append((field_depth, field_name, field_def))
            else:
                # 최상위 필드로 추가
                response_structure["data"]["attribute"][field_name] = field_def
                
                # 현재 필드를 스택에 추가
                parent_stack.append((field_depth, field_name, field_def))
        
        # data 필드는 항상 attribute를 가져야 함 (비어있어도 attribute: {})
        if "attribute" not in response_structure["data"]:
            response_structure["data"]["attribute"] = {}
        
        print(f"    응답 필드: {len(response_structure['data']['attribute'])}개")
        return response_structure
    
    def _normalize_data_type(self, type_str: str) -> str:
        """데이터 타입 정규화"""
        type_str_upper = type_str.upper()
        if 'STRING' in type_str_upper or 'STR' in type_str_upper or 'VARCHAR' in type_str_upper:
            return "String"
        elif 'INT' in type_str_upper or 'NUMBER' in type_str_upper:
            return "Integer"
        elif 'DATE' in type_str_upper or 'TIME' in type_str_upper:
            return "String"  # Date -> String으로 변경
        elif 'BOOL' in type_str_upper:
            return "Boolean"
        elif 'LIST' in type_str_upper or 'ARRAY' in type_str_upper:
            return "list"  # 소문자로 변경
        else:
            return "String"  # Object 등 기타 모든 타입 -> String
    
    def backup_config(self):
        """config.json 백업"""
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = f"config_backup_{timestamp}.json"
        
        with open(self.json_path, "r", encoding="utf-8") as f:
            content = f.read()
        
        with open(backup_path, "w", encoding="utf-8") as f:
            f.write(content)
        
        print(f"\n 백업 완료: {backup_path}")
        return backup_path
    
    def update_config_json(self, selected_interfaces: List[str]) -> Dict[str, Any]:
        """선택된 인터페이스를 config.json에 추가"""
        if not selected_interfaces:
            return {"added": [], "failed": []}
        
        # 백업 생성
        self.backup_config()
        
        added_codes = []
        failed_codes = []
        
        print("\n" + "="*60)
        print("config.json 업데이트")
        print()
        
        for sheet_name in selected_interfaces:
            try:
                # 시트 파싱
                request_data, response_data = self.parse_excel_sheet(sheet_name)
                
                if request_data is None or response_data is None:
                    failed_codes.append(sheet_name)
                    continue
                
                # H-01 → H_01 형식으로 변환
                h_code = sheet_name.replace("-", "_")
                
                # config.json에 추가 (request와 response는 최상위 레벨에 분리되어 있음)
                self.config_data["request"][h_code] = request_data
                
                # response는 최상위 레벨에 있음
                if "response" not in self.config_data:
                    self.config_data["response"] = {}
                self.config_data["response"][h_code] = response_data
                
                added_codes.append(h_code)
                print(f"✅ {h_code} 추가 완료")
                
            except Exception as e:
                print(f"❌ {sheet_name} 추가 실패: {e}")
                failed_codes.append(sheet_name)
        
        # 파일 저장
        if added_codes:
            with open(self.json_path, "w", encoding="utf-8") as f:
                json.dump(self.config_data, f, ensure_ascii=False, indent=2)
            print(f"\n {self.json_path} 저장 완료")
        
        return {
            "added": added_codes,
            "failed": failed_codes
        }
    
    def save_update_log(self, result: Dict[str, Any]):
        """업데이트 로그 저장"""
        log_entry = {
            "timestamp": datetime.now().isoformat(),
            "added_count": len(result["added"]),
            "added_codes": result["added"],
            "failed_count": len(result["failed"]),
            "failed_codes": result["failed"]
        }
        
        log_file = "update_log.json"
        
        # 기존 로그 읽기
        if os.path.exists(log_file):
            with open(log_file, "r", encoding="utf-8") as f:
                logs = json.load(f)
        else:
            logs = []
        
        logs.append(log_entry)
        
        # 로그 저장
        with open(log_file, "w", encoding="utf-8") as f:
            json.dump(logs, f, ensure_ascii=False, indent=2)
        
        print(f"📝 업데이트 로그 저장: {log_file}")
    
    def print_summary(self, result: Dict[str, Any]):
        """결과 요약 출력"""
        print("\n" + "="*60)
        print("완료")
        print()
        
        if result["added"]:
            print(f"\n✅ 추가된 인터페이스: {len(result['added'])}개")
            for code in result["added"]:
                print(f"   - {code}")
        
        if result["failed"]:
            print(f"\n❌ 실패한 인터페이스: {len(result['failed'])}개")
            for code in result["failed"]:
                print(f"   - {code}")
        
        if not result["added"] and not result["failed"]:
            print("\n⚠️ 처리된 항목이 없습니다.")
        
        print("\n" + "="*60)


def select_interfaces_to_delete(existing_interfaces: List[str]) -> List[str]:
    """삭제할 인터페이스 선택"""
    if not existing_interfaces:
        print("\n⚠️ 삭제할 인터페이스가 없습니다.")
        return []
    
    print("\n" + "="*60)
    print("삭제할 인터페이스 선택")
    print()
    
    # 인터페이스 목록을 간결하게 출력 (한 줄에 5개씩)
    print(f"\n기존 인터페이스 목록 ({len(existing_interfaces)}개):")
    for i in range(0, len(existing_interfaces), 5):
        batch = existing_interfaces[i:i+5]
        items = []
        for j, interface in enumerate(batch):
            idx = i + j + 1
            items.append(f"[{idx:2d}]{interface:8s}")
        print("  " + "  ".join(items))
    
    print("\n선택 방법:")
    print("  • 번호: 1 2 3 또는 1-10")
    print("  • H코드: H_100 H_103")
    print("  • 취소: q")
    print("\n⚠️ 주의: 삭제된 인터페이스는 복구할 수 없습니다!")
    print()
    
    user_input = input("삭제할 인터페이스 선택: ").strip()
    
    # 종료
    if user_input.lower() in ['q', 'quit', 'cancel', '']:
        print("❌ 취소되었습니다.")
        return []
    
    selected = []
    
    # 입력 파싱 (쉼표 또는 공백으로 분리)
    user_input = user_input.replace(',', ' ')
    parts = [p.strip() for p in user_input.split() if p.strip()]
    
    for part in parts:
        # 범위 선택 (1-10)
        if '-' in part and part[0].isdigit():
            try:
                start, end = part.split('-')
                start_idx = int(start) - 1
                end_idx = int(end)
                selected.extend(existing_interfaces[start_idx:end_idx])
            except (ValueError, IndexError) as e:
                print(f"⚠️ 잘못된 범위: {part}")
                continue
        # 숫자 선택
        elif part.isdigit():
            idx = int(part) - 1
            if 0 <= idx < len(existing_interfaces):
                selected.append(existing_interfaces[idx])
            else:
                print(f"⚠️ 잘못된 번호: {part}")
        # H-코드로 직접 입력
        elif part.startswith('H-') or part.startswith('H_'):
            h_code = part.replace('-', '_')
            if h_code in existing_interfaces:
                selected.append(h_code)
            else:
                print(f"⚠️ 존재하지 않는 인터페이스: {part}")
    
    # 중복 제거
    selected = list(dict.fromkeys(selected))
    
    if selected:
        print(f"\n⚠️ {len(selected)}개 선택됨: {', '.join(selected)}")
        confirm = input("정말 삭제하시겠습니까? (yes/no) [yes]: ").strip().lower()
        # 엔터만 치면 yes로 처리
        if confirm != '' and confirm not in ['yes', 'y']:
            print("❌ 삭제가 취소되었습니다.")
            return []
        print("✅ 삭제를 진행합니다.")
    else:
        print("❌ 유효한 선택이 없습니다.")
    
    return selected


def run_delete_mode(manager: InterfaceSyncManager, args) -> None:
    """삭제 모드 실행"""
    print("\n" + "="*60)
    print("인터페이스 삭제")
    print()
    
    # 기존 인터페이스 목록 가져오기
    existing_codes = manager.get_existing_h_codes()
    existing_list = sorted(list(existing_codes), key=natural_sort_key)
    
    if not existing_list:
        print("\n⚠️ 삭제할 인터페이스가 없습니다.")
        return
    
    print(f"\n현재 등록된 인터페이스: {len(existing_list)}개")
    
    # 사용자 선택
    selected = select_interfaces_to_delete(existing_list)
    
    if not selected:
        print("\n 프로그램을 종료합니다.")
        return
    
    # 백업 및 출력 파일명 결정
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_file = f"config_backup_{timestamp}.json"
    
    # -o 옵션이 지정되었으면 그 파일로, 아니면 config.json으로
    output_file = args.output if args.output else "config.json"
    
    # 삭제 작업
    import copy
    import shutil
    new_data = copy.deepcopy(manager.config_data)
    
    deleted_codes = []
    failed_codes = []
    
    print("\n" + "="*60)
    print("삭제 중...")
    print()
    
    for h_code in selected:
        try:
            deleted = False
            
            # request에서 삭제
            if h_code in new_data.get("request", {}):
                del new_data["request"][h_code]
                deleted = True
            
            # response에서 삭제
            if h_code in new_data.get("response", {}):
                del new_data["response"][h_code]
                deleted = True
            
            if deleted:
                deleted_codes.append(h_code)
                print(f"✅ {h_code} 삭제 완료")
            else:
                failed_codes.append(h_code)
                print(f"⚠️ {h_code} 찾을 수 없음")
                
        except Exception as e:
            print(f"❌ {h_code} 삭제 실패: {e}")
            failed_codes.append(h_code)
    
    # 파일 저장
    if deleted_codes:
        # 기존 config.json 백업 (output_file이 config.json일 때만)
        if output_file == "config.json":
            print(f"\n 기존 파일 백업 중: {backup_file}")
            shutil.copy2("config.json", backup_file)
        
        # 파일에 저장
        print(f"업데이트 중: {output_file}")
        with open(output_file, "w", encoding="utf-8") as f:
            json.dump(new_data, f, ensure_ascii=False, indent=2)
        print("✅ 업데이트 완료")
        if output_file == "config.json":
            print(f"  백업: {backup_file}")
    
    # 로그 저장
    log_entry = {
        "timestamp": datetime.now().isoformat(),
        "operation": "delete",
        "deleted_count": len(deleted_codes),
        "deleted_codes": deleted_codes,
        "failed_count": len(failed_codes),
        "failed_codes": failed_codes
    }
    
    log_file = "update_log.json"
    if os.path.exists(log_file):
        with open(log_file, "r", encoding="utf-8") as f:
            logs = json.load(f)
    else:
        logs = []
    
    logs.append(log_entry)
    
    with open(log_file, "w", encoding="utf-8") as f:
        json.dump(logs, f, ensure_ascii=False, indent=2)
    
    # 결과 요약
    print("\n" + "="*60)
    print("완료")
    print()
    
    if deleted_codes:
        print(f"\n✅ 삭제된 인터페이스: {len(deleted_codes)}개")
        for code in deleted_codes:
            print(f"   - {code}")
        print(f"\n📁 업데이트된 파일: {output_file}")
        if output_file == "config.json":
            print(f" 백업 파일: {backup_file}")
    
    if failed_codes:
        print(f"\n❌ 실패한 인터페이스: {len(failed_codes)}개")
        for code in failed_codes:
            print(f"   - {code}")
    
    print("\n" + "="*60)
    print("\n✅ 모든 작업이 완료되었습니다!")


def parse_arguments():
    """커맨드라인 인자 파싱"""
    parser = argparse.ArgumentParser(
        description='KHC-케어챗 인터페이스 자동 구성 프로그램',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
사용 예시:
  %(prog)s                          # 대화형 모드로 실행 (추가)
  %(prog)s --delete                 # 삭제 모드로 실행
  %(prog)s -o config_new.json       # 출력 파일명 지정
  %(prog)s -e config.xlsx           # 엑셀 파일 지정
  %(prog)s --list                   # 신규 인터페이스만 나열
  %(prog)s --list-all               # 모든 인터페이스 목록 출력

자세한 내용은 README.md를 참조하세요.
        '''
    )
    
    parser.add_argument(
        '-c', '--config',
        default='config.json',
        help='입력 config.json 파일 경로 (기본값: config.json)'
    )
    
    parser.add_argument(
        '-e', '--excel',
        default='config.xlsx',
        help='엑셀 설계서 파일 경로 (기본값: config.xlsx)'
    )
    
    parser.add_argument(
        '-o', '--output',
        help='출력 파일명 (기본값: config_updated_YYYYMMDD_HHMMSS.json)'
    )
    
    parser.add_argument(
        '--list',
        action='store_true',
        help='신규 인터페이스 목록만 출력하고 종료'
    )
    
    parser.add_argument(
        '--delete',
        action='store_true',
        help='기존인터페이스 삭제'
    )
    
    parser.add_argument(
        '--list-all',
        action='store_true',
        help='모든 인터페이스 목록 출력하고 종료'
    )
    
    parser.add_argument(
        '-v', '--version',
        action='version',
        version='%(prog)s 1.0.0'
    )
    
    return parser.parse_args()


def print_welcome():
    """환영 메시지 및 프로그램 설명"""
    print("\n" + "="*60)
    print("KHC-케어챗 인터페이스 자동 구성 프로그램")
    print()
    print("\n 프로그램 설명:")
    print("   이 프로그램은 엑셀 설계서의 인터페이스 정의를")
    print("   config.json 파일로 자동 변환합니다.")
    print()
    print("   • 추가: 엑셀에서 신규 인터페이스 추가")
    print("   • 삭제: 기존 인터페이스 삭제 (q로 나가기)")
    print("   • 조회: 인터페이스 목록 확인")
    print()


def check_files_and_guide():
    """파일 존재 확인 및 안내"""
    config_exists = os.path.exists("config.json")
    excel_exists = os.path.exists("config.xlsx")
    
    if not config_exists or not excel_exists:
        print()
        print("파일 준비")
        print()
        print()
        
        if not config_exists:
            print("❌ config.json 파일이 없습니다.")
            print()
            print("👉 다음 단계:")
            print("   1. 병원의 config.json 파일을 준비하세요")
            print("   2. 이 프로그램이 있는 폴더에 'config.json' 이름으로 저장하세요")
            print()
        
        if not excel_exists:
            print("❌ config.xlsx 파일이 없습니다.")
            print()
            print("👉 다음 단계:")
            print("   1. 인터페이스 설계서 엑셀 파일을 준비하세요")
            print("   2. 이 프로그램이 있는 폴더에 'config.xlsx' 이름으로 저장하세요")
            print()
        
        print()
        print()
        print("파일을 준비한 후 프로그램을 다시 실행하세요.")
        print("   python sync_interface.py")
        print()
        return False
    
    return True


def run_interactive_mode():
    """대화형 명령어 모드"""
    print("\n" + "-"*40)
    print("명령어: add, delete, list, list-all, clear, help, exit")
    print("-"*40)
    
    # 매니저 초기화
    manager = InterfaceSyncManager()
    
    try:
        print(" config.json 파일 로드 중...")
        manager.load_config_json()
        print("✅ config.json 로드 완료")
    except json.JSONDecodeError as e:
        print(f"❌ config.json 형식 오류: {e}")
        return
    except Exception as e:
        print(f"❌ config.json 로드 실패: {e}")
        return
    
    while True:
        try:
            command_input = input("\n명령어> ").strip()
            
            if not command_input:
                continue
            
            # 명령어와 인자 분리
            parts = command_input.split(None, 1)
            command = parts[0].lower()
            args = parts[1] if len(parts) > 1 else ""
            
            # 종료
            if command == 'exit':
                print("\n프로그램을 종료합니다.")
                break
            
            # q는 하위 모드에서만 사용
            elif command in ['quit', 'q']:
                print("종료하려면 'exit'를 입력하세요.")
                continue
            
            # 도움말
            elif command in ['help', 'h']:
                print("\n명령어:")
                print("  a(add)       - 신규 인터페이스 추가")
                print("                 예: a 1 2 3 또는 a H-100 H-101")
                print("  d(delete)    - 인터페이스 삭제 (계속 삭제 모드, q로 나가기)")
                print("                 예: d 1 2 또는 d H_100")
                print("  l(list)      - 신규 목록")
                print("  la           - 전체 목록")
                print("  c(clear)     - 백업 파일 삭제")
                print("  exit         - 프로그램 종료")
            
            # 추가
            elif command in ['add', 'a']:
                run_add_mode_interactive(manager, args)
                # config.json이 업데이트되었으므로 다시 로드
                manager.load_config_json()
            
            # 삭제
            elif command in ['delete', 'd', 'del']:
                run_delete_mode_interactive(manager, args)
                # config.json이 업데이트되었으므로 다시 로드
                manager.load_config_json()
            
            # 신규 목록
            elif command in ['list', 'l']:
                try:
                    new_interfaces = manager.find_new_interfaces()
                    if new_interfaces:
                        print(f"\n신규 ({len(new_interfaces)}개):")
                        for i in range(0, len(new_interfaces), 5):
                            batch = new_interfaces[i:i+5]
                            items = [f"[{i+j+1:2d}]{interface:8s}" for j, interface in enumerate(batch)]
                            print("  " + "  ".join(items))
                    else:
                        print("\n✅ 모든 인터페이스가 최신 상태")
                except Exception as e:
                    print(f"\n❌ {e}")
            
            # 전체 목록
            elif command in ['list-all', 'la', 'listall']:
                existing_codes = manager.get_existing_h_codes()
                existing_list = sorted(list(existing_codes), key=natural_sort_key)
                print(f"\n전체 ({len(existing_list)}개):")
                for i in range(0, len(existing_list), 5):
                    batch = existing_list[i:i+5]
                    items = [f"[{i+j+1:2d}]{interface:8s}" for j, interface in enumerate(batch)]
                    print("  " + "  ".join(items))
            
            # 백업 파일 삭제
            elif command in ['clear', 'c', 'clean']:
                clear_backup_files()
            
            else:
                print(f"❌ 알 수 없는 명령어: {command}")
                print("   'help'를 입력하여 사용 가능한 명령어를 확인하세요.")
                print()
        
        except KeyboardInterrupt:
            print("\n\n 프로그램을 종료합니다.")
            break
        except Exception as e:
            print(f"❌ 오류 발생: {e}")
            print()


def parse_quick_selection(selection: str, available_list: List[str]) -> List[str]:
    """빠른 선택 문자열 파싱 (예: 1,2,3 또는 1 2 3 또는 1-5 또는 all 또는 H_100,H_103)"""
    if not selection:
        return []
    
    selected = []
    selection = selection.strip()
    
    # all 선택
    if selection.lower() == 'all':
        return available_list[:]
    
    # 쉼표 또는 공백으로 분리
    # 먼저 쉼표를 공백으로 치환한 후 공백으로 split
    selection = selection.replace(',', ' ')
    parts = [p.strip() for p in selection.split() if p.strip()]
    
    for part in parts:
        # 범위 선택 (1-5)
        if '-' in part and part[0].isdigit():
            try:
                start, end = part.split('-')
                start_idx = int(start) - 1
                end_idx = int(end)
                selected.extend(available_list[start_idx:end_idx])
            except (ValueError, IndexError) as e:
                print(f"⚠️ 잘못된 범위: {part}")
                continue
        # 숫자 선택
        elif part.isdigit():
            idx = int(part) - 1
            if 0 <= idx < len(available_list):
                selected.append(available_list[idx])
            else:
                print(f"⚠️ 잘못된 번호: {part}")
        # H-코드로 직접 입력
        elif part.startswith('H-') or part.startswith('H_'):
            h_code = part.replace('-', '_')
            if h_code in available_list:
                selected.append(h_code)
            else:
                # H- 형식을 다시 확인
                sheet_name = part.replace('_', '-')
                if sheet_name in available_list:
                    selected.append(sheet_name)
                else:
                    print(f"⚠️ 존재하지 않는 인터페이스: {part}")
    
    # 중복 제거
    return list(dict.fromkeys(selected))


def clear_backup_files():
    """백업 파일 일괄 삭제"""
    import glob
    
    backup_files = glob.glob("config_backup_*.json")
    
    if not backup_files:
        print("✅ 삭제할 백업 파일이 없습니다.")
        print()
        return
    
    print(f" 백업 파일 {len(backup_files)}개 발견:")
    for f in backup_files:
        print(f"  - {f}")
    print()
    
    confirm = input("모두 삭제하시겠습니까? (yes/no) [yes]: ").strip().lower()
    
    # 엔터만 치면 yes로 처리
    if confirm == '' or confirm in ['yes', 'y']:
        deleted_count = 0
        for f in backup_files:
            try:
                os.remove(f)
                deleted_count += 1
                print(f"✅ 삭제: {f}")
            except Exception as e:
                print(f"❌ 삭제 실패: {f} - {e}")
        
        print(f"\n✅ {deleted_count}개 파일이 삭제되었습니다.")
    else:
        print("❌ 취소되었습니다.")
    print()


def run_add_mode_interactive(manager: InterfaceSyncManager, quick_select: str = ""):
    """대화형 추가 모드"""
    print()
    print("인터페이스 추가")
    print()
    print()
    
    try:
        new_interfaces = manager.find_new_interfaces()
    except Exception as e:
        print(f"❌ 엑셀 파일 읽기 오류: {e}")
        print()
        return
    
    if not new_interfaces:
        print("✅ 모든 인터페이스가 최신 상태입니다.")
        print()
        return
    
    # 빠른 선택이 있으면 사용, 없으면 대화형으로
    if quick_select:
        selected = parse_quick_selection(quick_select, new_interfaces)
        if not selected:
            return
    else:
        # 사용자 선택
        selected = manager.select_interfaces(new_interfaces)
    
    if not selected:
        return
    
    # 선택 확인
    print(f"\n선택된 인터페이스 ({len(selected)}개):")
    for i, code in enumerate(selected, 1):
        print(f"  {i}. {code}")
    
    # 확인 메시지
    confirm = input("\n추가하시겠습니까? (yes/no) [yes]: ").strip().lower()
    if confirm and confirm not in ['y', 'yes']:
        print("❌ 취소되었습니다.\n")
        return
    
    # 백업 파일명
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_file = f"config_backup_{timestamp}.json"
    
    # 추가 작업
    import copy
    import shutil
    new_data = copy.deepcopy(manager.config_data)
    
    added_codes = []
    failed_codes = []
    
    print("\n" + "="*60)
    print("추가 중...")
    print()
    
    for sheet_name in selected:
        try:
            request_data, response_data = manager.parse_excel_sheet(sheet_name)
            
            if request_data is None or response_data is None:
                failed_codes.append(sheet_name)
                continue
            
            h_code = sheet_name.replace("-", "_")
            new_data["request"][h_code] = request_data
            
            if "response" not in new_data:
                new_data["response"] = {}
            new_data["response"][h_code] = response_data
            
            added_codes.append(h_code)
            print(f"✅ {h_code} 추가 완료")
            
        except Exception as e:
            print(f"❌ {sheet_name} 추가 실패: {e}")
            failed_codes.append(sheet_name)
    
    # 파일 저장
    if added_codes:
        # 기존 config.json 백업
        print(f"\n 기존 파일 백업 중: {backup_file}")
        shutil.copy2("config.json", backup_file)
        
        # request와 response를 자연스러운 순서로 정렬
        if "request" in new_data:
            sorted_request = dict(sorted(new_data["request"].items(), key=lambda x: natural_sort_key(x[0])))
            new_data["request"] = sorted_request
        
        if "response" in new_data:
            sorted_response = dict(sorted(new_data["response"].items(), key=lambda x: natural_sort_key(x[0])))
            new_data["response"] = sorted_response
        
        # config.json에 저장
        print("업데이트 중...")
        with open("config.json", "w", encoding="utf-8") as f:
            json.dump(new_data, f, ensure_ascii=False, indent=2)
        print("✅ 업데이트 완료")
        print(f"  백업: {backup_file}")
    
    # 로그 저장
    result = {"added": added_codes, "failed": failed_codes}
    manager.save_update_log(result)
    
    # 결과 요약
    print("\n" + "="*60)
    print("완료")
    print()
    
    if added_codes:
        print(f"\n✅ 추가된 인터페이스: {len(added_codes)}개")
        for code in added_codes:
            print(f"   - {code}")
        print(f"\n📁 업데이트된 파일: config.json")
        print(f" 백업 파일: {backup_file}")
    
    if failed_codes:
        print(f"\n❌ 실패한 인터페이스: {len(failed_codes)}개")
        for code in failed_codes:
            print(f"   - {code}")
    
    print()


def run_delete_mode_interactive(manager: InterfaceSyncManager, quick_select: str = ""):
    """대화형 삭제 모드"""
    print()
    print("인터페이스 삭제 (q로 종료)")
    print()
    
    while True:  # 삭제 모드 루프
        existing_codes = manager.get_existing_h_codes()
        existing_list = sorted(list(existing_codes), key=natural_sort_key)
        
        if not existing_list:
            print("⚠️ 삭제할 인터페이스가 없습니다.")
            return
        
        print(f"\n현재: {len(existing_list)}개")
        
        # 빠른 선택이 있으면 사용, 없으면 대화형으로
        if quick_select:
            selected = parse_quick_selection(quick_select, existing_list)
            if selected:
                print(f"\n선택: {', '.join(selected)}")
                
                # 확인
                confirm = input("\n정말 삭제하시겠습니까? (yes/no) [yes]: ").strip().lower()
                # 엔터만 치면 yes로 처리
                if confirm != '' and confirm not in ['yes', 'y']:
                    print("❌ 취소")
                    quick_select = ""  # 빠른 선택 초기화
                    continue
            else:
                return
            quick_select = ""  # 한 번만 사용하고 초기화
        else:
            # 사용자 선택
            selected = select_interfaces_to_delete(existing_list)
        
        if not selected:
            return
        
        # 백업 파일명
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_file = f"config_backup_{timestamp}.json"
        
        # 삭제 작업
        import copy
        import shutil
        new_data = copy.deepcopy(manager.config_data)
        
        deleted_codes = []
        failed_codes = []
        
        print("\n삭제 중...")
        
        for h_code in selected:
            try:
                deleted = False
                
                if h_code in new_data.get("request", {}):
                    del new_data["request"][h_code]
                    deleted = True
                
                if h_code in new_data.get("response", {}):
                    del new_data["response"][h_code]
                    deleted = True
                
                if deleted:
                    deleted_codes.append(h_code)
                    print(f"  ✅ {h_code}")
                else:
                    failed_codes.append(h_code)
                    print(f"  ⚠️ {h_code} 없음")
                    
            except Exception as e:
                print(f"  ❌ {h_code}: {e}")
                failed_codes.append(h_code)
        
        # 파일 저장
        if deleted_codes:
            print(f"\n저장 중...")
            shutil.copy2("config.json", backup_file)
            
            # request와 response를 자연스러운 순서로 정렬
            if "request" in new_data:
                sorted_request = dict(sorted(new_data["request"].items(), key=lambda x: natural_sort_key(x[0])))
                new_data["request"] = sorted_request
            
            if "response" in new_data:
                sorted_response = dict(sorted(new_data["response"].items(), key=lambda x: natural_sort_key(x[0])))
                new_data["response"] = sorted_response
            
            with open("config.json", "w", encoding="utf-8") as f:
                json.dump(new_data, f, ensure_ascii=False, indent=2)
            print(f"✅ {len(deleted_codes)}개 삭제 완료 (백업: {backup_file})")
            
            # 로그 저장
            log_entry = {
                "timestamp": datetime.now().isoformat(),
                "operation": "delete",
                "deleted_count": len(deleted_codes),
                "deleted_codes": deleted_codes,
                "failed_count": len(failed_codes),
                "failed_codes": failed_codes
            }
            
            log_file = "update_log.json"
            if os.path.exists(log_file):
                with open(log_file, "r", encoding="utf-8") as f:
                    logs = json.load(f)
            else:
                logs = []
            
            logs.append(log_entry)
            
            with open(log_file, "w", encoding="utf-8") as f:
                json.dump(logs, f, ensure_ascii=False, indent=2)
            
            # config 다시 로드
            manager.load_config_json()
        
        if failed_codes:
            print(f"❌ 실패: {', '.join(failed_codes)}")


def main():
    """메인 실행 함수"""
    args = parse_arguments()
    
    # 환영 메시지
    print_welcome()
    
    # 옵션이 지정된 경우 기존 방식으로 실행
    if args.list or args.list_all or args.delete or args.output:
        # 파일 존재 확인
        if not os.path.exists(args.excel):
            print(f"❌ 엑셀 파일을 찾을 수 없습니다: {args.excel}")
            print("   올바른 경로를 지정하거나 -e 옵션을 사용하세요.")
            sys.exit(1)
        
        if not os.path.exists(args.config):
            print(f"❌ config.json 파일을 찾을 수 없습니다: {args.config}")
            print("   올바른 경로를 지정하거나 -c 옵션을 사용하세요.")
            sys.exit(1)
        
        # 기존 로직 실행
        run_command_mode(args)
        return
    
    # 대화형 모드: 파일 확인 및 안내
    if not check_files_and_guide():
        sys.exit(1)
    
    # 대화형 명령어 모드 실행
    run_interactive_mode()


def run_command_mode(args):
    """기존 명령어 모드 (옵션이 지정된 경우)"""
    # 동기화 매니저 초기화
    manager = InterfaceSyncManager(
        excel_path=args.excel,
        json_path=args.config
    )
    
    try:
        
        # 1. config.json 로드 및 검증
        try:
            manager.load_config_json()
        except json.JSONDecodeError as e:
            print(f"❌ config.json 파일 형식 오류:")
            print(f"   {e}")
            print("   파일이 올바른 JSON 형식인지 확인하세요.")
            sys.exit(1)
        except KeyError as e:
            print(f"❌ config.json 구조 오류:")
            print(f"   필수 키가 없습니다: {e}")
            print("   'request'와 'response' 키가 있는지 확인하세요.")
            sys.exit(1)
        
        # --list-all 옵션: 전체 목록 출력
        if args.list_all:
            existing_codes = manager.get_existing_h_codes()
            existing_list = sorted(list(existing_codes), key=natural_sort_key)
            print(f"\n 전체 인터페이스 목록 ({len(existing_list)}개):")
            for i, interface in enumerate(existing_list, 1):
                print(f"  [{i:3d}] {interface}")
            return
        
        # --delete 옵션: 삭제 모드
        if args.delete:
            return run_delete_mode(manager, args)
        
        # 2. 신규 인터페이스 탐지 (추가 모드일 때만)
        try:
            new_interfaces = manager.find_new_interfaces()
        except Exception as e:
            print(f"❌ 엑셀 파일 읽기 오류:")
            print(f"   {e}")
            print("   엑셀 파일이 올바른 형식인지 확인하세요.")
            sys.exit(1)
        
        if not new_interfaces:
            print("\n✅ 모든 인터페이스가 최신 상태입니다.")
            print("   추가할 신규 인터페이스가 없습니다.")
            return
        
        # --list 옵션: 신규 목록만 출력
        if args.list:
            print(f"\n 신규 인터페이스 목록 ({len(new_interfaces)}개):")
            for i, interface in enumerate(new_interfaces, 1):
                print(f"  [{i:2d}] {interface}")
            return
        
        # 3. 사용자 선택
        selected = manager.select_interfaces(new_interfaces)
        
        if not selected:
            print("\n 프로그램을 종료합니다.")
            return
        
        # 4. 백업 및 출력 파일명 결정
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_file = f"config_backup_{timestamp}.json"
        
        # -o 옵션이 지정되었으면 그 파일로, 아니면 config.json으로
        output_file = args.output if args.output else "config.json"
        
        # 5. 업데이트 작업
        import copy
        import shutil
        new_data = copy.deepcopy(manager.config_data)
        
        added_codes = []
        failed_codes = []
        
        print("\n" + "="*60)
        print("추가 중...")
        print()
        
        for sheet_name in selected:
            try:
                # 시트 파싱
                request_data, response_data = manager.parse_excel_sheet(sheet_name)
                
                if request_data is None or response_data is None:
                    failed_codes.append(sheet_name)
                    continue
                
                # H-01 → H_01 형식으로 변환
                h_code = sheet_name.replace("-", "_")
                
                # 새 데이터에 추가
                new_data["request"][h_code] = request_data
                
                if "response" not in new_data:
                    new_data["response"] = {}
                new_data["response"][h_code] = response_data
                
                added_codes.append(h_code)
                print(f"✅ {h_code} 추가 완료")
                
            except Exception as e:
                print(f"❌ {sheet_name} 추가 실패: {e}")
                failed_codes.append(sheet_name)
        
        # 파일 저장
        if added_codes:
            # 기존 config.json 백업 (output_file이 config.json일 때만)
            if output_file == "config.json":
                print(f"\n 기존 파일 백업 중: {backup_file}")
                shutil.copy2("config.json", backup_file)
            
            # 파일에 저장
            print(f"업데이트 중: {output_file}")
            with open(output_file, "w", encoding="utf-8") as f:
                json.dump(new_data, f, ensure_ascii=False, indent=2)
            print("✅ 업데이트 완료")
            if output_file == "config.json":
                print(f"  백업: {backup_file}")
        
        # 결과 요약
        result = {
            "added": added_codes,
            "failed": failed_codes
        }
        
        manager.save_update_log(result)
        
        print("\n" + "="*60)
        print("완료")
        print()
        
        if added_codes:
            print(f"\n✅ 추가된 인터페이스: {len(added_codes)}개")
            for code in added_codes:
                print(f"   - {code}")
            print(f"\n📁 업데이트된 파일: {output_file}")
            if output_file == "config.json":
                print(f" 백업 파일: {backup_file}")
        
        if failed_codes:
            print(f"\n❌ 실패한 인터페이스: {len(failed_codes)}개")
            for code in failed_codes:
                print(f"   - {code}")
        
        if not added_codes and not failed_codes:
            print("\n⚠️ 처리된 항목이 없습니다.")
        
        print("\n" + "="*60)
        print("\n✅ 모든 작업이 완료되었습니다!")
        
    except KeyboardInterrupt:
        print("\n\n⚠️ 사용자에 의해 중단되었습니다.")
        sys.exit(0)
    except Exception as e:
        print(f"\n❌ 예상치 못한 오류 발생:")
        print(f"   {e}")
        print("\n상세 오류 정보:")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()

