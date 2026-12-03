# -*- coding: utf-8 -*-
"""
[의도]
`세트모델_완_번역완료.xlsx` 데이터를 최초 로딩 시 메모리에 해시 인덱스(Dictionary)로 적재하여,
매 검색마다 Excel 전체를 Scan하지 않고 O(1) 속도로
'C열(하위 생산 모델 코드) -> A열(생산 모델 코드) -> 동일 A열 전체 행(B~E열)'을 조회하는 전용 검색 엔진입니다.
"""

import os
import threading
from collections import defaultdict
from typing import Dict, List, Set, Tuple, Any, Optional

import openpyxl


def _clean_cell(val: Any) -> str:
    """
    [의도]
    빈 셀(None 등)은 빈 문자열("")로 유지하며, NULL/N/A 등의 임의 값을 생성하지 않습니다.
    """
    if val is None:
        return ""
    return str(val).strip()


class SetModelSearchIndex:
    """
    [의도]
    - c_to_a_map: C열(하위 생산 모델 코드, 소문자) -> 연결된 A열(생산 모델 코드) Set
    - a_to_rows_map: A열(생산 모델 코드) -> 해당 A열과 연결된 전체 행(A~E열) 리스트
    - unique_c_list: 자동완성 부분일치 검색용 (c_lower, c_orig, a_codes_preview) 리스트
    """

    def __init__(self, excel_path: str):
        self.excel_path = excel_path
        self.lock = threading.Lock()
        self.loaded_mtime: Optional[float] = None

        self.c_to_a_map: Dict[str, Set[str]] = defaultdict(set)
        self.c_orig_map: Dict[str, str] = {}
        self.a_to_rows_map: Dict[str, List[Dict[str, str]]] = defaultdict(list)
        self.unique_c_list: List[Tuple[str, str]] = []
        self.total_rows: int = 0

    def ensure_loaded(self) -> Tuple[bool, str]:
        """
        [의도]
        최초 조회 시 또는 파일 수정 시각(mtime)이 변경된 경우에만 메모리에 인덱스를 구축합니다.
        """
        if not os.path.exists(self.excel_path):
            return False, "세트모델_완_번역완료.xlsx 파일을 찾을 수 없습니다."

        current_mtime = os.path.getmtime(self.excel_path)
        if self.loaded_mtime == current_mtime and self.total_rows > 0:
            return True, ""

        with self.lock:
            # 이중 체크 (Double-checked locking)
            current_mtime = os.path.getmtime(self.excel_path)
            if self.loaded_mtime == current_mtime and self.total_rows > 0:
                return True, ""

            c_to_a: Dict[str, Set[str]] = defaultdict(set)
            c_orig: Dict[str, str] = {}
            a_to_rows: Dict[str, List[Dict[str, str]]] = defaultdict(list)
            row_count = 0

            wb = openpyxl.load_workbook(self.excel_path, read_only=True, data_only=True)
            try:
                ws = wb.active
                # 1행은 헤더이므로 2행부터 순회
                for row in ws.iter_rows(min_row=2, min_col=1, max_col=5, values_only=True):
                    a_val = _clean_cell(row[0] if len(row) > 0 else None)
                    b_val = _clean_cell(row[1] if len(row) > 1 else None)
                    c_val = _clean_cell(row[2] if len(row) > 2 else None)
                    d_val = _clean_cell(row[3] if len(row) > 3 else None)
                    e_val = _clean_cell(row[4] if len(row) > 4 else None)

                    # 완전 빈 행만 제외 (B~E열 일부가 비어 있어도 행을 삭제하지 않음)
                    if not (a_val or b_val or c_val or d_val or e_val):
                        continue

                    row_count += 1
                    row_obj = {
                        "a": a_val,
                        "b": b_val,
                        "c": c_val,
                        "d": d_val,
                        "e": e_val,
                    }

                    if a_val:
                        a_to_rows[a_val].append(row_obj)

                    if c_val:
                        c_lower = c_val.lower()
                        if c_lower not in c_orig:
                            c_orig[c_lower] = c_val
                        if a_val:
                            c_to_a[c_lower].add(a_val)
            finally:
                wb.close()

            unique_c = sorted(c_orig.items(), key=lambda x: x[1])

            self.c_to_a_map = c_to_a
            self.c_orig_map = c_orig
            self.a_to_rows_map = a_to_rows
            self.unique_c_list = unique_c
            self.total_rows = row_count
            self.loaded_mtime = current_mtime

        return True, ""

    def autocomplete(self, query: str, limit: int = 25) -> Dict[str, Any]:
        """
        [의도]
        입력 문자열이 C열(하위 생산 모델 코드)에 포함된 모델을 찾아 자동완성 후보로 반환합니다.
        접두사 일치(startswith)를 우선 정렬하고, 그 외 부분일치를 이어서 표시합니다.
        """
        ok, err = self.ensure_loaded()
        if not ok:
            return {"success": False, "message": err, "suggestions": []}

        q = (query or "").strip().lower()
        if not q:
            return {"success": True, "suggestions": []}

        prefix_matches: List[Dict[str, Any]] = []
        contains_matches: List[Dict[str, Any]] = []

        for c_lower, c_orig in self.unique_c_list:
            if q in c_lower:
                a_list = sorted(list(self.c_to_a_map.get(c_lower, set())))
                item = {
                    "c_code": c_orig,
                    "a_codes": a_list[:3],
                    "a_count": len(a_list),
                }
                if c_lower.startswith(q):
                    prefix_matches.append(item)
                else:
                    contains_matches.append(item)
                if len(prefix_matches) >= limit and len(contains_matches) >= limit:
                    break

        suggestions = (prefix_matches + contains_matches)[:limit]
        return {"success": True, "suggestions": suggestions}

    def search(self, query: str) -> Dict[str, Any]:
        """
        [의도]
        1. C열 Index에서 입력된 하위 생산 모델 코드를 조회합니다. (정확 일치 우선, 없을 시 부분 일치)
        2. 매핑된 A열 생산 모델 코드 목록을 확보합니다.
        3. A열 Index에서 해당 생산 모델 코드와 연결된 전체 행(B~E열 포함)을 O(1)로 조회합니다.
        4. 사용자가 검색한 하위 생산 모델 코드와 일치하는 행에는 `is_matched: True`를 표시하여 강조할 수 있게 합니다.
        """
        ok, err = self.ensure_loaded()
        if not ok:
            return {"success": False, "message": err, "rows": [], "matched_a_codes": []}

        q_raw = (query or "").strip()
        if not q_raw:
            return {"success": True, "query": "", "matched_a_codes": [], "rows": []}

        q_lower = q_raw.lower()

        # 1단계: C열 Index 조회 (정확 일치 우선 -> 없으면 부분 일치 C코드 수집)
        matched_c_lowers: List[str] = []
        if q_lower in self.c_to_a_map:
            matched_c_lowers = [q_lower]
        else:
            # 부분일치 검색 (최대 50개 C코드까지만 매핑하여 과도한 결과 폭주 방지)
            for c_lower, _ in self.unique_c_list:
                if q_lower in c_lower:
                    matched_c_lowers.append(c_lower)
                    if len(matched_c_lowers) >= 50:
                        break

        if not matched_c_lowers:
            return {
                "success": True,
                "query": q_raw,
                "matched_a_codes": [],
                "rows": [],
            }

        # 2단계: C열 -> A열 생산 모델 코드 확인 (중복 제거, 순서 유지)
        target_a_codes: List[str] = []
        seen_a: Set[str] = set()
        for c_l in matched_c_lowers:
            for a_cd in sorted(self.c_to_a_map.get(c_l, set())):
                if a_cd not in seen_a:
                    seen_a.add(a_cd)
                    target_a_codes.append(a_cd)

        # 3단계: A열 Index -> 동일 생산 모델 코드의 전체 행 조회
        matched_c_set = set(matched_c_lowers)
        result_rows: List[Dict[str, Any]] = []
        for a_cd in target_a_codes:
            for r in self.a_to_rows_map.get(a_cd, []):
                c_l = r["c"].lower()
                is_exact_match = (c_l == q_lower)
                is_partial_match = (c_l in matched_c_set)
                result_rows.append({
                    "a": r["a"],
                    "b": r["b"],
                    "c": r["c"],
                    "d": r["d"],
                    "e": r["e"],
                    "is_matched": is_exact_match or is_partial_match,
                })

        return {
            "success": True,
            "query": q_raw,
            "matched_a_codes": target_a_codes,
            "rows": result_rows,
        }
