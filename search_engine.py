# -*- coding: utf-8 -*-
"""
[의도]
번역 완료된 `*_번역완료.xlsx` 데이터를 최초 로딩 시 메모리에 해시 인덱스(Dictionary)로 적재하여,
매 검색마다 Excel 전체를 Scan하지 않고 O(1) 속도로
'B열(마스터_PROD_MODEL_CD) + C열(CHILD_PROD_MODEL_CD) -> A열(PROD_MODEL_CD) -> 동일 A열 전체 행(D~G열)'을
조회하는 전용 검색 엔진입니다.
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
    - code_to_a_map: B열(마스터_PROD_MODEL_CD) 및 C열(CHILD_PROD_MODEL_CD) 소문자 -> 연결된 A열 Set
    - code_sources_map: 각 모델 코드가 어느 열(마스터/하위)에서 발견되었는지 기록
    - a_to_rows_map: A열(PROD_MODEL_CD) -> 해당 A열과 연결된 전체 행(A, D~G열 포함) 리스트
    - unique_code_list: 자동완성·부분일치 검색용 (code_lower, code_orig) 리스트
    """

    def __init__(self, target_path: str):
        # 파일 경로 또는 폴더 경로를 모두 지원합니다. (폴더인 경우 최신 *_번역완료.xlsx 자동 선택)
        self.target_path = target_path
        self.lock = threading.Lock()
        self.loaded_mtime: Optional[float] = None
        self.loaded_file_path: Optional[str] = None

        self.code_to_a_map: Dict[str, Set[str]] = defaultdict(set)
        self.code_sources_map: Dict[str, Set[str]] = defaultdict(set)
        self.code_orig_map: Dict[str, str] = {}
        self.a_to_rows_map: Dict[str, List[Dict[str, str]]] = defaultdict(list)
        self.unique_code_list: List[Tuple[str, str]] = []
        self.total_rows: int = 0

    def _resolve_target_file(self) -> Optional[str]:
        """
        [의도]
        target_path가 디렉터리면 가장 최근 수정된 `*_번역완료.xlsx` 파일을 선택하고,
        파일 경로면 해당 파일이 존재할 때 그 경로를 반환합니다.
        """
        if os.path.isfile(self.target_path):
            return self.target_path

        if os.path.isdir(self.target_path):
            latest_path: Optional[str] = None
            latest_mtime: float = -1.0
            try:
                with os.scandir(self.target_path) as entries:
                    for entry in entries:
                        if not entry.is_file():
                            continue
                        name = entry.name
                        if name.startswith("~$") or not name.endswith("_번역완료.xlsx"):
                            continue
                        mtime = entry.stat().st_mtime
                        if mtime > latest_mtime:
                            latest_mtime = mtime
                            latest_path = entry.path
            except OSError:
                return None
            return latest_path

        return None

    def ensure_loaded(self) -> Tuple[bool, str]:
        """
        [의도]
        최초 조회 시, 대상 파일이 바뀌었거나 수정 시각(mtime)이 변경된 경우에만 메모리에 인덱스를 구축합니다.
        """
        excel_path = self._resolve_target_file()
        if not excel_path or not os.path.exists(excel_path):
            return False, "번역 완료된 '*_번역완료.xlsx' 파일을 찾을 수 없습니다. 먼저 전처리·번역을 실행해주세요."

        current_mtime = os.path.getmtime(excel_path)
        if (
            self.loaded_file_path == excel_path
            and self.loaded_mtime == current_mtime
            and self.total_rows > 0
        ):
            return True, ""

        with self.lock:
            # 이중 체크 (Double-checked locking)
            excel_path = self._resolve_target_file()
            if not excel_path or not os.path.exists(excel_path):
                return False, "번역 완료된 '*_번역완료.xlsx' 파일을 찾을 수 없습니다. 먼저 전처리·번역을 실행해주세요."

            current_mtime = os.path.getmtime(excel_path)
            if (
                self.loaded_file_path == excel_path
                and self.loaded_mtime == current_mtime
                and self.total_rows > 0
            ):
                return True, ""

            code_to_a: Dict[str, Set[str]] = defaultdict(set)
            code_sources: Dict[str, Set[str]] = defaultdict(set)
            code_orig: Dict[str, str] = {}
            a_to_rows: Dict[str, List[Dict[str, str]]] = defaultdict(list)
            row_count = 0

            wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
            try:
                ws = wb.active
                # 1행 헤더를 확인하여 새 A~G열 구조(B열: 마스터_PROD_MODEL_CD, E열: CHILD_DIVISION_CD, F열: 간략 설명)인지 판별합니다.
                header_row = next(ws.iter_rows(min_row=1, max_row=1, min_col=1, max_col=7, values_only=True), None)
                header_norm = [
                    _clean_cell(v).upper() for v in (header_row or ())
                ]
                is_new_ag_layout = (
                    len(header_norm) >= 6
                    and (
                        header_norm[1] == "마스터_PROD_MODEL_CD"
                        or (len(header_norm) >= 5 and header_norm[4] == "CHILD_DIVISION_CD")
                    )
                )

                # 1행은 헤더이므로 2행부터 순회
                for row in ws.iter_rows(min_row=2, min_col=1, max_col=7, values_only=True):
                    if is_new_ag_layout:
                        # 새 구조: A(PROD_MODEL_CD), B(마스터_PROD_MODEL_CD), C(CHILD_PROD_MODEL_CD),
                        #          D(CHILD_PART_NO_DESC), E(CHILD_DIVISION_CD), F(간략 설명), G(상세 설명)
                        a_val = _clean_cell(row[0] if len(row) > 0 else None)
                        master_val = _clean_cell(row[1] if len(row) > 1 else None)
                        c_val = _clean_cell(row[2] if len(row) > 2 else None)
                        d_val = _clean_cell(row[3] if len(row) > 3 else None)
                        b_val = _clean_cell(row[4] if len(row) > 4 else None)
                        e_val = _clean_cell(row[5] if len(row) > 5 else None)
                        detail_val = _clean_cell(row[6] if len(row) > 6 else None)
                    else:
                        # 기존 구조: A(생산 모델 코드), B(CHILD_DIVISION_CD), C(CHILD_PROD_MODEL_CD),
                        #            D(CHILD_PART_NO_DESC), E(간략 설명), F(상세 설명)
                        a_val = _clean_cell(row[0] if len(row) > 0 else None)
                        master_val = ""
                        b_val = _clean_cell(row[1] if len(row) > 1 else None)
                        c_val = _clean_cell(row[2] if len(row) > 2 else None)
                        d_val = _clean_cell(row[3] if len(row) > 3 else None)
                        e_val = _clean_cell(row[4] if len(row) > 4 else None)
                        detail_val = _clean_cell(row[5] if len(row) > 5 else None)

                    # 완전 빈 행만 제외 (일부 열이 비어 있어도 행을 삭제하지 않음)
                    if not (a_val or master_val or b_val or c_val or d_val or e_val or detail_val):
                        continue

                    row_count += 1
                    row_obj = {
                        "a": a_val,
                        "master_prod_cd": master_val,
                        "b": b_val,
                        "c": c_val,
                        "d": d_val,
                        "e": e_val,
                        "detail": detail_val,
                    }

                    if a_val:
                        a_to_rows[a_val].append(row_obj)

                    # B열(마스터_PROD_MODEL_CD)과 C열(CHILD_PROD_MODEL_CD) 모두 검색 색인에 등록합니다.
                    for code_val, source_label in ((master_val, "마스터"), (c_val, "하위")):
                        if not code_val:
                            continue
                        code_lower = code_val.lower()
                        if code_lower not in code_orig:
                            code_orig[code_lower] = code_val
                        code_sources[code_lower].add(source_label)
                        if a_val:
                            code_to_a[code_lower].add(a_val)
            finally:
                wb.close()

            unique_codes = sorted(code_orig.items(), key=lambda x: x[1])

            self.code_to_a_map = code_to_a
            self.code_sources_map = code_sources
            self.code_orig_map = code_orig
            self.a_to_rows_map = a_to_rows
            self.unique_code_list = unique_codes
            self.total_rows = row_count
            self.loaded_mtime = current_mtime
            self.loaded_file_path = excel_path

        return True, ""

    def autocomplete(self, query: str, limit: int = 25) -> Dict[str, Any]:
        """
        [의도]
        입력 문자열이 B열(마스터_PROD_MODEL_CD) 또는 C열(CHILD_PROD_MODEL_CD)에 포함된 모델을 찾아
        자동완성 후보로 반환합니다. 접두사 일치(startswith)를 우선 정렬하고, 출처(마스터/하위)를 함께 제공합니다.
        """
        ok, err = self.ensure_loaded()
        if not ok:
            return {"success": False, "message": err, "suggestions": []}

        q = (query or "").strip().lower()
        if not q:
            return {"success": True, "suggestions": []}

        prefix_matches: List[Dict[str, Any]] = []
        contains_matches: List[Dict[str, Any]] = []

        for code_lower, code_orig in self.unique_code_list:
            if q in code_lower:
                a_list = sorted(list(self.code_to_a_map.get(code_lower, set())))
                sources = sorted(list(self.code_sources_map.get(code_lower, set())))
                item = {
                    "code": code_orig,
                    "c_code": code_orig,
                    "sources": sources,
                    "a_codes": a_list[:3],
                    "a_count": len(a_list),
                }
                if code_lower.startswith(q):
                    prefix_matches.append(item)
                else:
                    contains_matches.append(item)
                if len(prefix_matches) >= limit and len(contains_matches) >= limit:
                    break

        suggestions = (prefix_matches + contains_matches)[:limit]
        return {
            "success": True,
            "target_file": os.path.basename(self.loaded_file_path or ""),
            "suggestions": suggestions,
        }

    def search(self, query: str) -> Dict[str, Any]:
        """
        [의도]
        1. B열(마스터_PROD_MODEL_CD) + C열(CHILD_PROD_MODEL_CD) 통합 Index에서 입력된 코드를 조회합니다. (정확 일치 우선 -> 부분 일치)
        2. 매핑된 A열(PROD_MODEL_CD) 목록을 확보합니다.
        3. A열 Index에서 해당 모델과 연결된 전체 행(A, D~G열 포함)을 O(1)로 조회합니다.
        4. B열 또는 C열이 검색 코드와 일치한 행에는 `is_matched: True`를 표시하여 강조할 수 있게 합니다.
        """
        ok, err = self.ensure_loaded()
        if not ok:
            return {"success": False, "message": err, "rows": [], "matched_a_codes": []}

        q_raw = (query or "").strip()
        if not q_raw:
            return {"success": True, "query": "", "matched_a_codes": [], "rows": []}

        q_lower = q_raw.lower()

        # 1단계: B열+C열 통합 Index 조회 (정확 일치 우선 -> 없으면 부분 일치 코드 최대 50개 수집)
        matched_code_lowers: List[str] = []
        if q_lower in self.code_to_a_map:
            matched_code_lowers = [q_lower]
        else:
            for code_lower, _ in self.unique_code_list:
                if q_lower in code_lower:
                    matched_code_lowers.append(code_lower)
                    if len(matched_code_lowers) >= 50:
                        break

        if not matched_code_lowers:
            return {
                "success": True,
                "query": q_raw,
                "target_file": os.path.basename(self.loaded_file_path or ""),
                "matched_a_codes": [],
                "rows": [],
            }

        # 2단계: 매칭된 B/C열 -> A열 생산 모델 코드 확인 (중복 제거, 순서 유지)
        target_a_codes: List[str] = []
        seen_a: Set[str] = set()
        for code_l in matched_code_lowers:
            for a_cd in sorted(self.code_to_a_map.get(code_l, set())):
                if a_cd not in seen_a:
                    seen_a.add(a_cd)
                    target_a_codes.append(a_cd)

        # 3단계: A열 Index -> 동일 생산 모델 코드의 전체 행 조회 (D~G열 포함)
        matched_code_set = set(matched_code_lowers)
        result_rows: List[Dict[str, Any]] = []
        for a_cd in target_a_codes:
            for r in self.a_to_rows_map.get(a_cd, []):
                master_l = r.get("master_prod_cd", "").lower()
                c_l = r["c"].lower()
                is_matched = (
                    (master_l in matched_code_set)
                    or (c_l in matched_code_set)
                )
                result_rows.append({
                    "a": r["a"],
                    "master_prod_cd": r.get("master_prod_cd", ""),
                    "b": r["b"],
                    "c": r["c"],
                    "d": r["d"],
                    "e": r["e"],
                    "detail": r.get("detail", ""),
                    "is_matched": is_matched,
                })

        return {
            "success": True,
            "query": q_raw,
            "target_file": os.path.basename(self.loaded_file_path or ""),
            "matched_a_codes": target_a_codes,
            "rows": result_rows,
        }
