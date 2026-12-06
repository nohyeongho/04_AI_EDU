# -*- coding: utf-8 -*-
"""
[의도]
`01_셋트모델` 폴더 내 Excel 파일(.xlsx, .xls)을 자동 인식하고,
선택된 파일의 D열(D2 ~ 마지막 행) 영문 설명을 해석하여 E열에 한글 설명을 자동 입력한 뒤
`{원본파일명}_번역완료.xlsx`로 저장하는 세트모델 설명 해석·번역 전처리 Tool 백엔드입니다.

핵심 설계:
1. 원본 보존 원칙: 원본 Excel 파일은 절대 수정하지 않고 `*_번역완료.xlsx` 새 파일로 저장합니다.
2. 중복 설명 캐시 처리: Pandas/openpyxl로 고유 D열 문장만 먼저 추출하여 1회 해석 후 캐시(O(1))로 매핑합니다.
3. 빈 셀 및 기존 E열 보호:
   - D열이 빈칸이면 E열도 빈칸으로 유지합니다 (NULL, N/A, 없음, 번역 불가 등 입력 금지).
   - 기본값은 E열이 빈 행만 번역하며, '기존 E열 값 덮어쓰기' 옵션 선택 시에만 덮어씁니다.
4. 백그라운드 비동기 처리 및 실시간 진행 상태(전체/완료/남은 건수/진행률/현재 파일명/완료 여부) 제공.
"""

import io
import os
import time
import uuid
import json
import zipfile
import datetime
import threading
import asyncio
from copy import copy
from typing import List, Dict, Any, Optional

import pandas as pd
import openpyxl
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment
from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import StreamingResponse, FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

from translator_engine import GLOBAL_TRANSLATOR
from search_engine import SetModelSearchIndex

app = FastAPI(title="세트모델 설명 해석·번역 전처리 Tool", version="1.0.0")

# [의도] 로컬 브라우저 접속 시 CORS 차단 방지
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def get_output_filename(orig_filename: str) -> str:
    """
    [의도]
    원본 파일명(예: 세트모델_완.xlsx 또는 .xls)을 받아
    결과 파일명(예: 세트모델_완_번역완료.xlsx)을 생성합니다.
    """
    stem, _ = os.path.splitext(orig_filename)
    return f"{stem}_번역완료.xlsx"


class TranslationJob:
    """
    [의도]
    백그라운드에서 실행되는 번역 작업의 실시간 진행 상태를 스레드 안전(Thread-safe)하게 관리합니다.
    표시 항목:
    - 전체 대상 건수 (total_count)
    - 처리 완료 건수 (done_count)
    - 남은 건수 (remaining_count)
    - 진행률 (progress_percent)
    - 현재 처리 중인 파일명 (current_file)
    - 완료 여부 (is_finished)
    """

    def __init__(self, job_id: str, filenames: List[str], overwrite_existing: bool):
        self.job_id = job_id
        self.filenames = filenames
        self.overwrite_existing = overwrite_existing
        self.lock = threading.Lock()

        self.current_file = filenames[0] if filenames else ""
        self.status_text = "작업 준비 중..."
        self.total_count = 0
        self.done_count = 0
        self.remaining_count = 0
        self.progress_percent = 0

        self.files_total = len(filenames)
        self.files_done = 0
        self.unique_translated_count = 0
        self.cache_hit_count = 0

        self.output_files: List[Dict[str, Any]] = []
        self.preview_rows: List[Dict[str, str]] = []
        self.logs: List[str] = []

        self.is_finished = False
        self.has_error = False
        self.error_message = ""
        self.start_time = time.time()
        self.duration_sec = 0.0

    def add_log(self, msg: str):
        now_str = datetime.datetime.now().strftime("%H:%M:%S")
        entry = f"[{now_str}] {msg}"
        with self.lock:
            self.logs.append(entry)
            if len(self.logs) > 200:
                self.logs.pop(0)

    def update_progress(
        self,
        current_file: Optional[str] = None,
        status_text: Optional[str] = None,
        total_count: Optional[int] = None,
        done_count: Optional[int] = None,
    ):
        with self.lock:
            if current_file is not None:
                self.current_file = current_file
            if status_text is not None:
                self.status_text = status_text
            if total_count is not None:
                self.total_count = total_count
            if done_count is not None:
                self.done_count = done_count

            self.remaining_count = max(0, self.total_count - self.done_count)
            if self.total_count > 0:
                pct = int((self.done_count / self.total_count) * 100)
                self.progress_percent = min(99 if not self.is_finished else 100, max(0, pct))

    def mark_completed(self):
        with self.lock:
            self.done_count = self.total_count
            self.remaining_count = 0
            self.progress_percent = 100
            self.is_finished = True
            self.status_text = "번역 완료"
            self.duration_sec = round(time.time() - self.start_time, 2)

    def mark_error(self, err_msg: str):
        with self.lock:
            self.has_error = True
            self.is_finished = True
            self.error_message = err_msg
            self.status_text = f"오류 발생: {err_msg}"
            self.duration_sec = round(time.time() - self.start_time, 2)

    def to_dict(self) -> Dict[str, Any]:
        with self.lock:
            return {
                "job_id": self.job_id,
                "current_file": self.current_file,
                "status_text": self.status_text,
                "total_count": self.total_count,
                "done_count": self.done_count,
                "remaining_count": self.remaining_count,
                "progress_percent": self.progress_percent,
                "files_total": self.files_total,
                "files_done": self.files_done,
                "unique_translated_count": self.unique_translated_count,
                "cache_hit_count": self.cache_hit_count,
                "output_files": list(self.output_files),
                "preview_rows": list(self.preview_rows),
                "logs": list(self.logs),
                "is_finished": self.is_finished,
                "has_error": self.has_error,
                "error_message": self.error_message,
                "duration_sec": round(time.time() - self.start_time, 2) if not self.is_finished else self.duration_sec,
            }


class JobManager:
    def __init__(self):
        self.jobs: Dict[str, TranslationJob] = {}
        self.lock = threading.Lock()

    def create_job(self, filenames: List[str], overwrite_existing: bool) -> TranslationJob:
        job_id = uuid.uuid4().hex
        job = TranslationJob(job_id, filenames, overwrite_existing)
        with self.lock:
            self.jobs[job_id] = job
        return job

    def get_job(self, job_id: str) -> Optional[TranslationJob]:
        with self.lock:
            return self.jobs.get(job_id)


GLOBAL_JOB_MANAGER = JobManager()


def _is_empty_cell_value(val: Any) -> bool:
    """
    [의도]
    셀 값이 None이거나 공백 문자열이거나 결측 표현인 경우 빈칸으로 판정합니다.
    """
    if val is None:
        return True
    s = str(val).strip()
    return s == "" or s.lower() in ("nan", "none", "<na>")


def _normalize_header_name(val: Any) -> str:
    """
    [의도]
    헤더 셀 문자열의 공백/줄바꿈을 정리하고 대문자로 정규화합니다.
    """
    if _is_empty_cell_value(val):
        return ""
    return " ".join(str(val).strip().split()).upper()


# [의도] 원본 Excel 파일에서 추출할 4개 필수 컬럼 + EFFECTIVITY_DATE 필터 컬럼 후보명
SOURCE_COLUMN_ALIASES: Dict[str, List[str]] = {
    "A": ["생산 모델 코드", "생산모델 코드", "생산모델코드", "PROD_MODEL_CD"],
    "B": ["CHILD_DIVISION_CD", "하위 사업부 코드", "하위사업부코드"],
    "C": ["CHILD_PROD_MODEL_CD", "하위 생산 모델 코드", "하위생산모델코드"],
    "D": ["CHILD_PART_NO_DESC", "하위 부품번호 설명", "하위부품번호설명"],
    "EFF": ["EFFECTIVITY_DATE"],
}

OUTPUT_HEADERS = [
    "PROD_MODEL_CD",
    "마스터_PROD_MODEL_CD",
    "CHILD_PROD_MODEL_CD",
    "CHILD_PART_NO_DESC",
    "CHILD_DIVISION_CD",
    "간략 설명",
    "상세 설명",
]

# [의도] 모델명마스터.xlsx(약 26MB)를 매번 다시 읽지 않도록 파일 수정 시각(mtime) 기반 메모리 캐시를 유지합니다.
_MODEL_MASTER_LOCK = threading.Lock()
_MODEL_MASTER_CACHE: Dict[str, Any] = {
    "mtime": None,
    "map": {},
}
MODEL_MASTER_FILENAME = "모델명마스터.xlsx"


def _load_model_master_map(job: Optional[TranslationJob] = None) -> Dict[str, str]:
    """
    [의도]
    경로 내 모델명마스터.xlsx에서 SALES_MODEL_CD와 첫 번째 PROD_MODEL_CD를 읽어
    {대문자 SALES_MODEL_CD: PROD_MODEL_CD} 매핑 사전을 반환합니다.
    동일한 SALES_MODEL_CD가 여러 행에 존재하면 첫 번째 값만 채택합니다.
    """
    master_path = os.path.join(BASE_DIR, MODEL_MASTER_FILENAME)
    if not os.path.exists(master_path):
        if job:
            job.add_log(f"⚠️ [{MODEL_MASTER_FILENAME}] 파일을 찾을 수 없어 B열(마스터_PROD_MODEL_CD)은 빈칸으로 처리합니다.")
        return {}

    current_mtime = os.path.getmtime(master_path)
    with _MODEL_MASTER_LOCK:
        if _MODEL_MASTER_CACHE["mtime"] == current_mtime and _MODEL_MASTER_CACHE["map"]:
            if job:
                job.add_log(f"⚡ [{MODEL_MASTER_FILENAME}] 캐시된 매핑 데이터 사용 ({len(_MODEL_MASTER_CACHE['map']):,}건)")
            return _MODEL_MASTER_CACHE["map"]

        if job:
            job.add_log(f"📖 [{MODEL_MASTER_FILENAME}] 모델명 마스터 매핑 테이블 로딩 중...")

        master_map: Dict[str, str] = {}
        wb = openpyxl.load_workbook(master_path, read_only=True, data_only=True)
        try:
            ws = wb.active
            header_iter = ws.iter_rows(min_row=1, max_row=1, values_only=True)
            header_row = next(header_iter, None)
            if not header_row:
                raise ValueError(f"[{MODEL_MASTER_FILENAME}] 1행 헤더가 비어 있습니다.")

            normalized = [_normalize_header_name(v) for v in header_row]
            idx_sales: Optional[int] = None
            idx_prod: Optional[int] = None

            # PROD_MODEL_CD가 여러 열에 중복 존재할 수 있으므로 첫 번째로 등장하는 열을 사용합니다.
            for idx, col_name in enumerate(normalized):
                if idx_prod is None and col_name == "PROD_MODEL_CD":
                    idx_prod = idx
                if idx_sales is None and col_name == "SALES_MODEL_CD":
                    idx_sales = idx

            if idx_sales is None or idx_prod is None:
                raise ValueError(
                    f"[{MODEL_MASTER_FILENAME}] 필수 컬럼(SALES_MODEL_CD, PROD_MODEL_CD)을 찾을 수 없습니다."
                )

            # 필요한 컬럼까지만 슬라이싱 읽기하여 대용량 엑셀 파싱 부하를 최소화합니다.
            max_needed_col = max(idx_sales, idx_prod) + 1
            for row in ws.iter_rows(min_row=2, min_col=1, max_col=max_needed_col, values_only=True):
                sales_val = row[idx_sales] if idx_sales < len(row) else None
                prod_val = row[idx_prod] if idx_prod < len(row) else None
                if _is_empty_cell_value(sales_val) or _is_empty_cell_value(prod_val):
                    continue

                sales_key = str(sales_val).strip().upper()
                prod_str = str(prod_val).strip()
                if sales_key and sales_key not in master_map:
                    master_map[sales_key] = prod_str
        finally:
            wb.close()

        _MODEL_MASTER_CACHE["mtime"] = current_mtime
        _MODEL_MASTER_CACHE["map"] = master_map

        if job:
            job.add_log(f"✅ [{MODEL_MASTER_FILENAME}] 매핑 테이블 로드 완료 ({len(master_map):,}개 모델)")

        return master_map


def _resolve_column_indices(header_row: List[Any]) -> Dict[str, Optional[int]]:
    """
    [의도]
    1행 헤더에서 A(생산 모델 코드), B(CHILD_DIVISION_CD), C(CHILD_PROD_MODEL_CD),
    D(CHILD_PART_NO_DESC), EFF(EFFECTIVITY_DATE) 컬럼의 0-based 인덱스를 찾습니다.
    """
    normalized_headers = [_normalize_header_name(v) for v in header_row]
    col_map: Dict[str, Optional[int]] = {"A": None, "B": None, "C": None, "D": None, "EFF": None}

    for target_key, aliases in SOURCE_COLUMN_ALIASES.items():
        alias_upper = [a.upper() for a in aliases]
        for idx, h in enumerate(normalized_headers):
            if h in alias_upper:
                col_map[target_key] = idx
                break

    return col_map


def _read_excel_rows_fast(file_path: str) -> List[tuple]:
    """
    [의도]
    .xlsx / .xls 파일을 시트별로 고속 로드하여 [(sheet_name, rows_list), ...] 형태로 반환합니다.
    calamine 엔진을 우선 사용하고, 실패 시 openpyxl(read_only) 또는 pandas 기본 엔진으로 폴백합니다.
    """
    ext = os.path.splitext(file_path)[1].lower()
    sheets_data = []

    if ext == ".xlsx":
        try:
            xl = pd.ExcelFile(file_path, engine="calamine")
            for s_name in xl.sheet_names:
                df_s = xl.parse(s_name, header=None, dtype=object)
                rows = [tuple(r) for r in df_s.itertuples(index=False, name=None)]
                sheets_data.append((s_name, rows))
            return sheets_data
        except Exception:
            wb_ro = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
            try:
                for ws in wb_ro.worksheets:
                    rows = list(ws.iter_rows(values_only=True))
                    sheets_data.append((ws.title, rows))
            finally:
                wb_ro.close()
            return sheets_data
    else:
        xl = pd.ExcelFile(file_path)
        for s_name in xl.sheet_names:
            df_s = xl.parse(s_name, header=None, dtype=object)
            rows = [tuple(r) for r in df_s.itertuples(index=False, name=None)]
            sheets_data.append((s_name, rows))
        return sheets_data


STANDALONE_SEARCH_HTML = os.path.join(BASE_DIR, "세트모델_검색기.html")


def _build_standalone_search_html(
    xlsx_path: str,
    job: Optional[TranslationJob] = None,
) -> Optional[str]:
    """
    [의도]
    전처리·번역이 완료된 A~G열 Excel 파일을 읽어, 서버 없이 파일 하나만 더블 클릭해
    열 수 있는 단독 HTML 검색기(세트모델_검색기.html)의 내장 RAW_DATA를 최신화합니다.
    """
    if not os.path.exists(STANDALONE_SEARCH_HTML):
        if job:
            job.add_log("⚠️ [세트모델_검색기.html] 템플릿 파일이 없어 단독 HTML 갱신을 건너뜁니다.")
        return None

    de_list: List[List[str]] = []
    de_index_map: Dict[tuple, int] = {}
    r_list: List[List[Any]] = []

    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=2, min_col=1, max_col=7, values_only=True):
                a_val = "" if _is_empty_cell_value(row[0] if len(row) > 0 else None) else str(row[0]).strip()
                b_val = "" if _is_empty_cell_value(row[1] if len(row) > 1 else None) else str(row[1]).strip()
                c_val = "" if _is_empty_cell_value(row[2] if len(row) > 2 else None) else str(row[2]).strip()
                d_val = "" if _is_empty_cell_value(row[3] if len(row) > 3 else None) else str(row[3]).strip()
                e_val = "" if _is_empty_cell_value(row[4] if len(row) > 4 else None) else str(row[4]).strip()
                f_val = "" if _is_empty_cell_value(row[5] if len(row) > 5 else None) else str(row[5]).strip()
                g_val = "" if _is_empty_cell_value(row[6] if len(row) > 6 else None) else str(row[6]).strip()

                if not (a_val or b_val or c_val or d_val or e_val or f_val or g_val):
                    continue

                de_key = (d_val, f_val, g_val)
                de_idx = de_index_map.get(de_key)
                if de_idx is None:
                    de_idx = len(de_list)
                    de_index_map[de_key] = de_idx
                    de_list.append([d_val, f_val, g_val])

                # 신형 단독 HTML 포맷: [A, B(마스터), C(하위), E(사업부), de_idx]
                r_list.append([a_val, b_val, c_val, e_val, de_idx])
    finally:
        wb.close()

    raw_json = json.dumps(
        {"de": de_list, "r": r_list},
        ensure_ascii=False,
        separators=(",", ":"),
    ).replace("</", "<\\/")

    with open(STANDALONE_SEARCH_HTML, "r", encoding="utf-8") as f:
        html_text = f.read()

    marker = "        const RAW_DATA = "
    start_idx = html_text.find(marker)
    if start_idx == -1:
        marker = "const RAW_DATA = "
        start_idx = html_text.find(marker)
    if start_idx == -1:
        raise ValueError("세트모델_검색기.html 내에서 'const RAW_DATA =' 위치를 찾을 수 없습니다.")

    end_idx = html_text.find("\n", start_idx)
    if end_idx == -1:
        end_idx = len(html_text)

    updated_html = (
        html_text[:start_idx]
        + f"        const RAW_DATA = {raw_json};"
        + html_text[end_idx:]
    )

    with open(STANDALONE_SEARCH_HTML, "w", encoding="utf-8") as f:
        f.write(updated_html)

    if job:
        job.add_log(f"🌐 단독 실행형 검색기 [세트모델_검색기.html] 최신 데이터({len(r_list):,}건) 반영 완료")

    return STANDALONE_SEARCH_HTML


def process_single_excel_file(
    file_path: str,
    overwrite_existing: bool,
    job: TranslationJob,
    cumulative_done_base: int,
) -> int:
    """
    [의도]
    원본 Excel 파일을 읽어 필수 컬럼과 EFFECTIVITY_DATE를 식별한 뒤,
    EFFECTIVITY_DATE 값이 없는 행은 삭제하고 모델명마스터.xlsx 매칭(B열)을 수행하여
    A(PROD_MODEL_CD), B(마스터_PROD_MODEL_CD), C(CHILD_PROD_MODEL_CD),
    D(CHILD_PART_NO_DESC), E(CHILD_DIVISION_CD), F(간략 설명), G(상세 설명) 순으로
    정렬한 `{원본파일명}_번역완료.xlsx`를 저장합니다.
    """
    orig_filename = os.path.basename(file_path)
    out_filename = get_output_filename(orig_filename)
    out_path = os.path.join(BASE_DIR, out_filename)

    job.update_progress(current_file=orig_filename, status_text=f"파일 로드 중: {orig_filename}")
    job.add_log(f"[{orig_filename}] 워크북 고속 로드 및 컬럼 분석 시작...")

    master_map = _load_model_master_map(job)
    sheets_data = _read_excel_rows_fast(file_path)

    # 1단계: 시트별 헤더 매핑 + EFFECTIVITY_DATE 공백 행 삭제 + 마스터 매칭 + 중복 제거 + 고유 D열 추출
    filtered_sheets: List[tuple] = []
    unique_d_set = set()
    seen_row_keys = set()
    total_raw_rows = 0
    dropped_no_eff_rows = 0
    dropped_dup_rows = 0
    matched_master_count = 0
    file_target_rows = 0

    for sheet_name, rows in sheets_data:
        if not rows:
            continue

        header_row = list(rows[0])
        col_map = _resolve_column_indices(header_row)

        missing_cols = [
            f"{k}({SOURCE_COLUMN_ALIASES[k][0]})"
            for k in ("A", "B", "C", "D")
            if col_map[k] is None
        ]
        if missing_cols:
            if len(sheets_data) == 1:
                raise ValueError(
                    f"[{orig_filename}] 필수 컬럼을 찾을 수 없습니다: {', '.join(missing_cols)}"
                )
            job.add_log(f"⚠️ [{sheet_name}] 시트에서 필수 컬럼({', '.join(missing_cols)})이 없어 건너뜁니다.")
            continue

        idx_a = col_map["A"]
        idx_b = col_map["B"]
        idx_c = col_map["C"]
        idx_d = col_map["D"]
        idx_eff = col_map["EFF"]

        if idx_eff is None:
            job.add_log(f"ℹ️ [{sheet_name}] EFFECTIVITY_DATE 컬럼이 없어 행 삭제 없이 전체 행을 처리합니다.")

        kept_rows: List[tuple] = []
        for r in rows[1:]:
            r_len = len(r)
            total_raw_rows += 1

            # EFFECTIVITY_DATE 값이 없는 항목은 전부 삭제
            if idx_eff is not None:
                eff_val = r[idx_eff] if idx_eff < r_len else None
                if _is_empty_cell_value(eff_val):
                    dropped_no_eff_rows += 1
                    continue

            a_val = r[idx_a] if idx_a < r_len else None
            b_val = r[idx_b] if idx_b < r_len else None
            c_val = r[idx_c] if idx_c < r_len else None
            d_val = r[idx_d] if idx_d < r_len else None

            # A~D열이 모두 빈 완전 공백 행은 제외
            if (
                _is_empty_cell_value(a_val)
                and _is_empty_cell_value(b_val)
                and _is_empty_cell_value(c_val)
                and _is_empty_cell_value(d_val)
            ):
                continue

            # pandas NaN 방지를 위해 빈 셀은 None으로 정규화
            a_clean = None if _is_empty_cell_value(a_val) else a_val
            div_clean = None if _is_empty_cell_value(b_val) else b_val
            c_clean = None if _is_empty_cell_value(c_val) else c_val
            d_clean = None if _is_empty_cell_value(d_val) else str(d_val).strip()

            # 세트모델 CHILD_PROD_MODEL_CD와 모델명마스터 SALES_MODEL_CD 비교 -> 일치 시 마스터 PROD_MODEL_CD 매핑 (없으면 빈칸)
            master_prod_cd: Optional[str] = None
            if c_clean is not None and master_map:
                c_lookup_key = str(c_clean).strip().upper()
                master_prod_cd = master_map.get(c_lookup_key)

            # A~E열 전체가 완전히 동일한 중복 행 제거 (공백 정규화 기준)
            row_key = (
                "" if a_clean is None else str(a_clean).strip(),
                "" if master_prod_cd is None else master_prod_cd,
                "" if c_clean is None else str(c_clean).strip(),
                "" if d_clean is None else d_clean,
                "" if div_clean is None else str(div_clean).strip(),
            )
            if row_key in seen_row_keys:
                dropped_dup_rows += 1
                continue
            seen_row_keys.add(row_key)

            if master_prod_cd is not None:
                matched_master_count += 1

            if d_clean is not None:
                unique_d_set.add(d_clean)

            # 출력 열 순서: A(PROD_MODEL_CD), B(마스터_PROD_MODEL_CD), C(CHILD_PROD_MODEL_CD), D(CHILD_PART_NO_DESC), E(CHILD_DIVISION_CD)
            kept_rows.append((a_clean, master_prod_cd, c_clean, d_clean, div_clean))

        file_target_rows += len(kept_rows)
        filtered_sheets.append((sheet_name, kept_rows))

    # 전체 대상 건수 보정
    with job.lock:
        if job.files_total == 1:
            job.total_count = file_target_rows
        else:
            job.total_count = max(job.total_count, cumulative_done_base + file_target_rows)

    job.add_log(
        f"[{orig_filename}] 원본 {total_raw_rows:,}건 중 EFFECTIVITY_DATE 미입력 {dropped_no_eff_rows:,}건 삭제, 중복 {dropped_dup_rows:,}건 제거 -> 유효 데이터 {file_target_rows:,}건 (마스터 매칭 {matched_master_count:,}건, 고유 설명 {len(unique_d_set):,}개)"
    )

    # 2단계: 고유 D열 문장에 대해 F열(간략 설명) + G열(상세 설명) 사전 일괄 생성
    pair_map = GLOBAL_TRANSLATOR.translate_pair_batch(list(unique_d_set))
    with job.lock:
        job.unique_translated_count += len(unique_d_set)
        job.cache_hit_count += max(0, file_target_rows - len(unique_d_set))

    # 3단계: A~G열을 포함한 새 Excel 워크북 생성 (write_only 고속 모드)
    wb_out = openpyxl.Workbook(write_only=True)
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")

    processed_in_file = 0
    batch_size = 2500

    if not filtered_sheets:
        ws_empty = wb_out.create_sheet(title="Sheet1")
        ws_empty.append(OUTPUT_HEADERS)

    for sheet_name, kept_rows in filtered_sheets:
        ws_out = wb_out.create_sheet(title=sheet_name)
        ws_out.freeze_panes = "A2"
        ws_out.column_dimensions["A"].width = 22
        ws_out.column_dimensions["B"].width = 24
        ws_out.column_dimensions["C"].width = 24
        ws_out.column_dimensions["D"].width = 38
        ws_out.column_dimensions["E"].width = 20
        ws_out.column_dimensions["F"].width = 44
        ws_out.column_dimensions["G"].width = 68

        # 1행 헤더 스타일 적용
        header_cells = []
        for h_title in OUTPUT_HEADERS:
            cell = WriteOnlyCell(ws_out, value=h_title)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_align
            header_cells.append(cell)
        ws_out.append(header_cells)

        for idx_row, (a_val, master_b_val, c_val, d_val, div_e_val) in enumerate(kept_rows, start=2):
            if d_val is None:
                brief_str = None
                detail_str = None
            else:
                brief_str, detail_str = pair_map.get(d_val) or (
                    GLOBAL_TRANSLATOR.translate_brief(d_val),
                    GLOBAL_TRANSLATOR.translate(d_val),
                )

                if len(job.preview_rows) < 50:
                    with job.lock:
                        if len(job.preview_rows) < 50:
                            job.preview_rows.append({
                                "row_no": str(idx_row),
                                "model_cd": str(a_val or ""),
                                "child_model_cd": str(c_val or ""),
                                "d_orig": d_val,
                                "e_brief": brief_str,
                                "f_detail": detail_str,
                                "e_trans": brief_str,
                            })

            ws_out.append([a_val, master_b_val, c_val, d_val, div_e_val, brief_str, detail_str])

            processed_in_file += 1
            if processed_in_file % batch_size == 0 or processed_in_file == file_target_rows:
                job.update_progress(
                    current_file=orig_filename,
                    status_text=f"전처리·번역 중: {orig_filename}",
                    done_count=cumulative_done_base + processed_in_file,
                )

    # 4단계: 새로운 Excel 파일(*_번역완료.xlsx)로 저장 (원본 파일 절대 수정 안 함)
    job.update_progress(
        current_file=orig_filename,
        status_text=f"결과 파일 저장 중: {out_filename}...",
        done_count=cumulative_done_base + processed_in_file,
    )
    job.add_log(f"[{orig_filename}] A~G열 전처리 및 간략·상세 설명 생성 완료 -> {out_filename} 저장 중...")

    try:
        wb_out.save(out_path)
    except PermissionError:
        wb_out.close()
        raise PermissionError(
            f"결과 파일({out_filename})이 현재 Excel 등 다른 프로그램에서 열려 있어 저장할 수 없습니다. 파일을 닫은 후 다시 실행해주세요."
        )
    wb_out.close()

    out_size_bytes = os.path.getsize(out_path)
    out_size_str = (
        f"{out_size_bytes / (1024 * 1024):.1f} MB"
        if out_size_bytes >= 1024 * 1024
        else f"{out_size_bytes / 1024:.1f} KB"
    )

    with job.lock:
        job.output_files.append({
            "orig_filename": orig_filename,
            "out_filename": out_filename,
            "rows_processed": file_target_rows,
            "size_str": out_size_str,
        })

    job.add_log(
        f"✅ [{out_filename}] 저장 완료 (최종 {file_target_rows:,}건 / 날짜미입력 제외 {dropped_no_eff_rows:,}건 / 중복제거 {dropped_dup_rows:,}건, 크기: {out_size_str})"
    )

    try:
        _build_standalone_search_html(out_path, job)
    except Exception as html_err:
        job.add_log(f"⚠️ 단독 HTML 검색기(세트모델_검색기.html) 갱신 중 오류: {html_err}")

    return file_target_rows


def run_translation_job_in_background(job_id: str, valid_paths: List[str], overwrite_existing: bool):
    """
    [의도]
    백그라운드 스레드에서 선택된 파일들을 순차 처리하며 UI 멈춤을 방지합니다.
    """
    job = GLOBAL_JOB_MANAGER.get_job(job_id)
    if not job:
        return

    try:
        # 초기 대상 건수 빠른 사전 스캔 (다중 파일 선택 시에도 정확한 전체 건수 표시)
        total_estimated = 0
        for fp in valid_paths:
            fname = os.path.basename(fp)
            job.update_progress(current_file=fname, status_text=f"대상 건수 확인 중: {fname}")
            try:
                xl = pd.ExcelFile(fp, engine="calamine")
                for s in xl.sheet_names:
                    df_s = xl.parse(s, usecols=[0])
                    total_estimated += len(df_s)
            except Exception:
                try:
                    wb_ro = openpyxl.load_workbook(fp, read_only=True)
                    for ws_ro in wb_ro.worksheets:
                        total_estimated += max(0, (ws_ro.max_row or 1) - 1)
                    wb_ro.close()
                except Exception:
                    pass

        job.update_progress(total_count=total_estimated, done_count=0)
        job.add_log(f"전체 번역 대상 확인 완료: 총 {len(valid_paths)}개 파일, {total_estimated:,}건")

        cumulative_done = 0
        for idx, fp in enumerate(valid_paths):
            rows_done = process_single_excel_file(
                file_path=fp,
                overwrite_existing=overwrite_existing,
                job=job,
                cumulative_done_base=cumulative_done,
            )
            cumulative_done += rows_done
            with job.lock:
                job.files_done = idx + 1

        job.mark_completed()
        job.add_log(f"🎉 모든 번역 작업이 완료되었습니다. (총 {cumulative_done:,}건 처리 완료)")

    except Exception as e:
        err_msg = str(e)
        job.add_log(f"❌ 오류 발생: {err_msg}")
        job.mark_error(err_msg)


# ─────────────────────────────────────────────────────────────
# API 엔드포인트
# ─────────────────────────────────────────────────────────────

@app.get("/api/files")
def list_excel_files():
    """
    [의도]
    `01_셋트모델` 폴더를 스캔하여 `.xlsx`, `.xls` 파일 목록을 자동 반환합니다.
    - 엑셀 임시 잠금 파일(`~$`) 및 결과 파일(`*_번역완료.xlsx`)은 원본 선택 목록에서 제외합니다.
    - 각 원본 파일에 대해 이미 생성된 번역 완료 파일 존재 여부도 함께 알려줍니다.
    """
    target_exts = {".xlsx", ".xls"}
    files = []

    try:
        for entry in os.scandir(BASE_DIR):
            if not entry.is_file():
                continue
            name = entry.name
            ext = os.path.splitext(name)[1].lower()
            if ext not in target_exts:
                continue
            if name.startswith("~$"):
                continue
            if name.endswith("_번역완료.xlsx") or name.endswith("_번역완료.xls"):
                continue

            stat = entry.stat()
            size_bytes = stat.st_size
            size_str = (
                f"{size_bytes / (1024 * 1024):.1f} MB"
                if size_bytes >= 1024 * 1024
                else f"{size_bytes / 1024:.1f} KB"
            )
            mod_dt = datetime.datetime.fromtimestamp(stat.st_mtime)

            out_name = get_output_filename(name)
            out_path = os.path.join(BASE_DIR, out_name)
            has_translated = os.path.exists(out_path)

            files.append({
                "filename": name,
                "size_str": size_str,
                "size_bytes": size_bytes,
                "mtime": stat.st_mtime,
                "modified_at": mod_dt.strftime("%Y-%m-%d %H:%M"),
                "out_filename": out_name,
                "has_translated": has_translated,
            })

        # 파일명 정렬 (세트모델_완.xlsx 등 주요 파일이 보기 좋게 정렬되도록 이름순/최신순 정렬)
        files.sort(key=lambda x: x["filename"])
        return {"success": True, "folder_name": os.path.basename(BASE_DIR), "files": files}
    except Exception as e:
        return JSONResponse(
            status_code=500,
            content={"success": False, "message": f"폴더 스캔 실패: {str(e)}", "files": []},
        )


class StartJobRequest(BaseModel):
    filenames: List[str]
    overwrite_existing: bool = False


@app.post("/api/translate/start")
def start_translation(req: StartJobRequest):
    """
    [의도]
    사용자가 선택한 Excel 파일들에 대해 백그라운드 해석·번역 작업을 시작합니다.
    선택하지 않은 파일은 절대 수정하거나 처리하지 않습니다.
    """
    if not req.filenames:
        raise HTTPException(status_code=400, detail="번역할 Excel 파일을 선택해주세요.")

    valid_paths: List[str] = []
    for fn in req.filenames:
        safe_name = os.path.basename(fn)
        fp = os.path.join(BASE_DIR, safe_name)
        if os.path.exists(fp) and os.path.isfile(fp):
            valid_paths.append(fp)

    if not valid_paths:
        raise HTTPException(status_code=404, detail="선택한 파일을 폴더에서 찾을 수 없습니다.")

    job = GLOBAL_JOB_MANAGER.create_job(
        filenames=[os.path.basename(p) for p in valid_paths],
        overwrite_existing=req.overwrite_existing,
    )

    worker = threading.Thread(
        target=run_translation_job_in_background,
        args=(job.job_id, valid_paths, req.overwrite_existing),
        daemon=True,
    )
    worker.start()

    return {"success": True, "job_id": job.job_id}


@app.get("/api/translate/{job_id}/stream")
async def stream_translation_progress(job_id: str):
    """
    [의도]
    SSE(Server-Sent Events)를 통해 번역 진행 상태(전체/완료/남은 건수/진행률/현재 파일명)를 실시간 전송합니다.
    """
    job = GLOBAL_JOB_MANAGER.get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="작업 정보를 찾을 수 없습니다.")

    async def event_generator():
        try:
            while True:
                payload = job.to_dict()
                yield f"data: {json.dumps(payload, ensure_ascii=False)}\n\n"
                if job.is_finished:
                    break
                await asyncio.sleep(0.2)
        except asyncio.CancelledError:
            pass

    return StreamingResponse(
        event_generator(),
        media_type="text/event-stream",
        headers={
            "Cache-Control": "no-cache",
            "Connection": "keep-alive",
            "X-Accel-Buffering": "no",
        },
    )


@app.get("/api/translate/{job_id}/status")
def get_translation_status(job_id: str):
    """
    [의도]
    SSE 연결 보조용 폴링(Polling) 상태 조회 API입니다.
    """
    job = GLOBAL_JOB_MANAGER.get_job(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="작업 정보를 찾을 수 없습니다.")
    return {"success": True, "data": job.to_dict()}


@app.get("/api/download")
def download_translated_file(
    filenames: str = Query(..., description="콤마(,)로 구분된 결과 파일명 또는 원본 파일명"),
):
    """
    [의도]
    번역 완료된 `*_번역완료.xlsx` 파일을 브라우저로 다운로드합니다.
    - 1개 파일인 경우 해당 `.xlsx` 파일을 직접 다운로드합니다.
    - 여러 개 파일이 선택된 경우 하나의 `.zip` 압축 파일로 묶어 일괄 다운로드합니다.
    """
    raw_list = [f.strip() for f in filenames.split(",") if f.strip()]
    if not raw_list:
        raise HTTPException(status_code=400, detail="다운로드할 파일이 지정되지 않았습니다.")

    target_paths: List[str] = []
    for name in raw_list:
        safe_name = os.path.basename(name)
        if not (safe_name.endswith("_번역완료.xlsx") or safe_name.endswith("_번역완료.xls")):
            safe_name = get_output_filename(safe_name)
        fp = os.path.join(BASE_DIR, safe_name)
        if os.path.exists(fp):
            target_paths.append(fp)

    if not target_paths:
        raise HTTPException(status_code=404, detail="번역 완료된 결과 파일을 찾을 수 없습니다. 먼저 [번역 시작]을 실행해주세요.")

    if len(target_paths) == 1:
        single_path = target_paths[0]
        dl_name = os.path.basename(single_path)
        return FileResponse(
            path=single_path,
            filename=dl_name,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    # 다중 파일 ZIP 스트리밍 다운로드
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in target_paths:
            zf.write(p, arcname=os.path.basename(p))
    zip_buffer.seek(0)

    zip_filename = f"세트모델_번역완료_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
    from urllib.parse import quote
    encoded_zip_name = quote(zip_filename)

    return StreamingResponse(
        zip_buffer,
        media_type="application/zip",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{encoded_zip_name}"
        },
    )


# ─────────────────────────────────────────────────────────────
# 세트모델 생산모델 검색기 인덱스 및 API (B·C열 -> A열 -> 전체 행 D~G열 조회)
# ─────────────────────────────────────────────────────────────

# [의도] BASE_DIR 내 가장 최근에 생성/수정된 '*_번역완료.xlsx' 파일을 자동으로 선택합니다.
GLOBAL_SEARCH_INDEX = SetModelSearchIndex(BASE_DIR)


@app.get("/api/search/autocomplete")
def search_autocomplete(q: str = Query("", description="검색할 마스터 또는 하위 생산 모델 코드 일부")):
    """
    [의도]
    B열(마스터_PROD_MODEL_CD) 및 C열(CHILD_PROD_MODEL_CD) 중 입력 문자열이 포함된 후보 목록을 자동완성으로 반환합니다.
    """
    return GLOBAL_SEARCH_INDEX.autocomplete(q, limit=25)


@app.get("/api/search")
def search_by_child_model(q: str = Query("", description="마스터 또는 하위 생산 모델 코드")):
    """
    [의도]
    B열(마스터_PROD_MODEL_CD) 또는 C열(CHILD_PROD_MODEL_CD)을 검색해 A열 생산 모델 코드를 확인한 뒤,
    동일한 A열 생산 모델 코드를 가진 모든 행의 D~G열 정보를 반환합니다.
    """
    return GLOBAL_SEARCH_INDEX.search(q)


# 정적 웹 UI 서빙
STATIC_DIR = os.path.join(BASE_DIR, "static")
os.makedirs(STATIC_DIR, exist_ok=True)
app.mount("/", StaticFiles(directory=STATIC_DIR, html=True), name="static")

if __name__ == "__main__":
    import uvicorn
    import webbrowser

    # [의도] 서버 기동 직후 기본 웹 브라우저로 UI 화면을 자동 오픈합니다.
    threading.Timer(1.5, lambda: webbrowser.open("http://127.0.0.1:8000")).start()
    uvicorn.run("app:app", host="127.0.0.1", port=8000, reload=False)
