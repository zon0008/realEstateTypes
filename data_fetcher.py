"""
data_fetcher.py
====================================================================
권역별 매핑, 병렬 고속 API 수집(ThreadPoolExecutor) 및 권역별 로컬 CSV 캐싱 모듈

핵심 최적화 설계:
1. PublicDataReader로 전국 법정동 코드(시군구 5자리)를 불러온 뒤,
   4가지 권역 프리셋 그룹으로 매핑하여 필요한 시·군·구만 선별 호출합니다.
   - 권역 1: 수도권(서울·경기·인천)
   - 권역 2: 지방 5대 광역시(부산·대구·광주·대전·울산)
   - 권역 3: 충청/강원/영남/호남·제주권 (지방 권역 개별 선택)
   - 권역 4: 개별 시·도 직접 선택 (예: 경기도만, 인천광역시만 단독 선택 가능)
2. concurrent.futures.ThreadPoolExecutor(max_workers=5)로 여러 시·군·구 API를
   동시에 병렬 호출하여 조회 속도를 획기적으로 단축합니다.
3. 조회 시작 전 예상 API 호출 건수와 예상 소요 시간(초)을 사전 계산해 트래픽 낭비를 방지합니다.
4. 수집 결과는 `./cache/{권역명}_{유형}_{년월}.csv` 형식으로 저장되어,
   동일 조건 재조회 시 API 호출 없이 0.1초 만에 즉시 불러옵니다.
5. API 인증키 오류 또는 일일 트래픽 초과 감지 시 모든 워커 스레드를 즉시 안전 중단하고
   명확한 한국어 안내 예외를 발생시킵니다.
"""

from __future__ import annotations

import concurrent.futures
import re
import threading
import time
import urllib.parse
import xml.etree.ElementTree as ET
from datetime import date
from pathlib import Path
from typing import Callable, Dict, Iterable, List, Optional, Tuple

import numpy as np
import pandas as pd
import requests

# PublicDataReader 임포트 (국토교통부 실거래가 API & 법정동 코드 제공)
try:
    import PublicDataReader as pdr
    from PublicDataReader import TransactionPrice
except ImportError:  # pragma: no cover
    pdr = None
    TransactionPrice = None


# ====================================================================
# 1. 상수 · 부동산 유형 · 권역 프리셋 매핑 정의
# ====================================================================

# 로컬 CSV 캐시 저장 폴더 경로
DEFAULT_CACHE_DIR = Path("./cache")

# 병렬 API 호출 시 동시 실행 스레드 개수 (공공데이터포털 부하를 고려한 권장값: 5)
MAX_WORKERS = 5

# 네이버 부동산 코드 기준 3종 분석 대상 부동산 유형 (전월세 + 매매 OpenAPI 엔드포인트)
PROPERTY_TYPES: Dict[str, Dict[str, str]] = {
    "A01": {
        "code": "A01",
        "label": "소형 아파트",
        "short_label": "아파트",
        "pdr_type": "아파트",
        "api_name": "국토교통부 아파트 전월세 실거래가 자료",
        "endpoint": "https://apis.data.go.kr/1613000/RTMSDataSvcAptRent/getRTMSDataSvcAptRent",
        "sale_api_name": "국토교통부 아파트 매매 실거래가 자료",
        "sale_endpoint": "https://apis.data.go.kr/1613000/RTMSDataSvcAptTrade/getRTMSDataSvcAptTrade",
    },
    "C03": {
        "code": "C03",
        "label": "빌라(연립/다세대)",
        "short_label": "빌라",
        "pdr_type": "연립다세대",
        "api_name": "국토교통부 연립다세대 전월세 실거래가 자료",
        "endpoint": "https://apis.data.go.kr/1613000/RTMSDataSvcRHRent/getRTMSDataSvcRHRent",
        "sale_api_name": "국토교통부 연립다세대 매매 실거래가 자료",
        "sale_endpoint": "https://apis.data.go.kr/1613000/RTMSDataSvcRHTrade/getRTMSDataSvcRHTrade",
    },
    "D02": {
        "code": "D02",
        "label": "오피스텔",
        "short_label": "오피스텔",
        "pdr_type": "오피스텔",
        "api_name": "국토교통부 오피스텔 전월세 실거래가 자료",
        "endpoint": "https://apis.data.go.kr/1613000/RTMSDataSvcOffiRent/getRTMSDataSvcOffiRent",
        "sale_api_name": "국토교통부 오피스텔 매매 실거래가 자료",
        "sale_endpoint": "https://apis.data.go.kr/1613000/RTMSDataSvcOffiTrade/getRTMSDataSvcOffiTrade",
    },
}

# 대시보드 권역 선택 모드 라벨 상수
MODE_CAPITAL = "수도권(서울·경기·인천)"
MODE_METRO5 = "지방 5대 광역시"
MODE_REGIONAL = "충청/강원/영남/호남·제주권"
MODE_CUSTOM_SIDO = "개별 시·도 직접 선택"

# 권역 1 & 권역 2 시·도 매핑
CAPITAL_SIDOS: List[str] = ["서울특별시", "경기도", "인천광역시"]
METRO5_SIDOS: List[str] = ["부산광역시", "대구광역시", "광주광역시", "대전광역시", "울산광역시"]

# 권역 3: 지방 4대 권역별 시·도 매핑 (구/신 공식 행정구역 명칭 모두 호환)
SUB_REGION_GROUPS: Dict[str, List[str]] = {
    "충청권": ["충청북도", "충청남도", "세종특별자치시", "대전광역시"],
    "강원권": ["강원특별자치도", "강원도"],
    "영남권": ["경상북도", "경상남도", "부산광역시", "대구광역시", "울산광역시"],
    "호남·제주권": ["전북특별자치도", "전라북도", "전라남도", "광주광역시", "제주특별자치도"],
}

# 전월세 수집 데이터를 정규화할 표준 DataFrame 컬럼 목록
STANDARD_COLUMNS: List[str] = [
    "시도명",
    "시군구명",
    "시군구코드",
    "법정동",
    "유형코드",
    "부동산유형",
    "단지명",
    "전용면적",
    "보증금",
    "월세",
    "거래년월",
    "거래일",
    "층",
    "건축년도",
]

# 매매 수집 데이터를 정규화할 표준 DataFrame 컬럼 목록
SALE_STANDARD_COLUMNS: List[str] = [
    "시도명",
    "시군구명",
    "시군구코드",
    "법정동",
    "유형코드",
    "부동산유형",
    "단지명",
    "전용면적",
    "거래금액",
    "거래년월",
    "거래일",
    "층",
    "건축년도",
]

# 오프라인 환경 또는 법정동 코드 조회 실패 시 사용할 폴백 시·군·구 목록
FALLBACK_SIGUNGU_LIST: List[Tuple[str, str, str]] = [
    # 수도권 (서울·경기·인천)
    ("11620", "서울특별시", "관악구"),
    ("11500", "서울특별시", "강서구"),
    ("11560", "서울특별시", "영등포구"),
    ("11440", "서울특별시", "마포구"),
    ("11230", "서울특별시", "동대문구"),
    ("11215", "서울특별시", "광진구"),
    ("11530", "서울특별시", "구로구"),
    ("11545", "서울특별시", "금천구"),
    ("11710", "서울특별시", "송파구"),
    ("11350", "서울특별시", "노원구"),
    ("41115", "경기도", "수원시 팔달구"),
    ("41117", "경기도", "수원시 영통구"),
    ("41135", "경기도", "성남시 분당구"),
    ("41192", "경기도", "부천시 원미구"),
    ("41590", "경기도", "화성시"),
    ("41220", "경기도", "평택시"),
    ("41273", "경기도", "안산시 단원구"),
    ("41173", "경기도", "안양시 동안구"),
    ("28177", "인천광역시", "미추홀구"),
    ("28237", "인천광역시", "부평구"),
    ("28200", "인천광역시", "남동구"),
    # 지방 5대 광역시
    ("26230", "부산광역시", "부산진구"),
    ("26500", "부산광역시", "수영구"),
    ("26350", "부산광역시", "해운대구"),
    ("26290", "부산광역시", "남구"),
    ("27290", "대구광역시", "달서구"),
    ("27260", "대구광역시", "수성구"),
    ("27110", "대구광역시", "중구"),
    ("30170", "대전광역시", "서구"),
    ("30200", "대전광역시", "유성구"),
    ("30140", "대전광역시", "중구"),
    ("29140", "광주광역시", "서구"),
    ("29170", "광주광역시", "북구"),
    ("29200", "광주광역시", "광산구"),
    ("31140", "울산광역시", "남구"),
    ("31110", "울산광역시", "중구"),
    # 충청/강원/영남/호남·제주권 대표 거점
    ("36110", "세종특별자치시", "세종시"),
    ("44133", "충청남도", "천안시 서북구"),
    ("44200", "충청남도", "아산시"),
    ("43113", "충청북도", "청주시 흥덕구"),
    ("51110", "강원특별자치도", "춘천시"),
    ("51130", "강원특별자치도", "원주시"),
    ("51150", "강원특별자치도", "강릉시"),
    ("48125", "경상남도", "창원시 마산합포구"),
    ("48250", "경상남도", "김해시"),
    ("47113", "경상북도", "포항시 북구"),
    ("52111", "전북특별자치도", "전주시 완산구"),
    ("46130", "전라남도", "여수시"),
    ("50110", "제주특별자치도", "제주시"),
]


# ====================================================================
# 2. 커스텀 예외 클래스 (안전 중단 및 명확한 안내용)
# ====================================================================

class ApiError(Exception):
    """공공데이터 OpenAPI 호출 관련 최상위 예외 클래스."""


class ApiAuthError(ApiError):
    """인증키(Decoding Key) 오류 또는 3종 오픈API 활용 신청 미완료 시 발생."""


class ApiTrafficLimitError(ApiError):
    """공공데이터포털 일일 트래픽 한도 초과 시 발생."""


class ApiRequestError(ApiError):
    """네트워크 연결 실패, 타임아웃 또는 서버 일시 오류 시 발생."""


# ====================================================================
# 3. 기본 유틸리티 함수 (키 정규화, 연월 계산, 캐시 파일명 생성)
# ====================================================================

def normalize_service_key(api_key: str) -> str:
    """
    공공데이터포털 인증키를 안전한 Decoding 형태로 정규화합니다.
    Encoding 키(`%2B`, `%2F`, `%3D` 포함)를 붙여넣은 경우 자동으로 디코딩하여
    이중 인코딩 오류를 방지합니다.
    """
    cleaned = (api_key or "").strip()
    if "%" in cleaned:
        cleaned = urllib.parse.unquote(cleaned)
    return cleaned


def get_recent_year_months(months: int = 2, reference_date: Optional[date] = None) -> List[str]:
    """
    최근 N개월의 연월(`YYYYMM`) 문자열 리스트를 오래된 순으로 반환합니다.

    [실거래가 신고 지연 보정]
    국토교통부 실거래가 신고 기한(최대 30일) 때문에 매월 10일 이전에는 당월 거래량이
    극소수만 집계되어 '최근 1개월 증감률'이 왜곡될 수 있습니다.
    따라서 1~10일 사이에는 '직전 완료 월'을 기준 마지막 월로 자동 보정합니다.
    """
    months = max(1, min(int(months), 12))
    today = reference_date or date.today()

    end_year, end_month = today.year, today.month
    if today.day <= 10:
        end_month -= 1
        if end_month == 0:
            end_month = 12
            end_year -= 1

    ym_list: List[str] = []
    cur_year, cur_month = end_year, end_month
    for _ in range(months):
        ym_list.append(f"{cur_year}{cur_month:02d}")
        cur_month -= 1
        if cur_month == 0:
            cur_month = 12
            cur_year -= 1

    ym_list.reverse()
    return ym_list


def sanitize_filename_token(text: str) -> str:
    """파일명에 사용할 수 없는 특수문자나 공백을 안전한 밑줄(_)로 변환합니다."""
    cleaned = re.sub(r"[\\/:*?\"<>|\s·()]+", "_", str(text).strip())
    return cleaned.strip("_") or "전체"


def build_region_cache_key(
    region_mode: str,
    selected_sub_regions: Optional[List[str]] = None,
    selected_sidos: Optional[List[str]] = None,
) -> str:
    """
    선택된 권역 설정에 따라 로컬 CSV 캐시 파일명의 `{권역명}` 부분을 일관되게 생성합니다.
    예: '수도권', '지방5대광역시', '충청권', '경기도', '경기도_인천광역시'
    """
    if region_mode == MODE_CAPITAL:
        return "수도권"
    if region_mode == MODE_METRO5:
        return "지방5대광역시"
    if region_mode == MODE_REGIONAL and selected_sub_regions:
        joined = "_".join(sorted(selected_sub_regions))
        return sanitize_filename_token(joined)
    if region_mode == MODE_CUSTOM_SIDO and selected_sidos:
        short_names = [
            re.sub(r"특별시|광역시|특별자치시|특별자치도", "", s).strip()
            for s in sorted(selected_sidos)
        ]
        return sanitize_filename_token("_".join(short_names))
    return "사용자지정"


def get_region_cache_path(
    cache_dir: Path,
    region_key: str,
    type_code: str,
    ym: str,
) -> Path:
    """
    권역별 CSV 캐시 파일 경로를 반환합니다.
    규격: `./cache/{권역명}_{유형}_{년월}.csv` (예: `./cache/수도권_A01_202611.csv`)
    """
    cache_dir.mkdir(parents=True, exist_ok=True)
    safe_region = sanitize_filename_token(region_key)
    return cache_dir / f"{safe_region}_{type_code}_{ym}.csv"


def _to_float(value) -> float:
    """쉼표(,)나 공백이 포함된 숫자 문자열을 안전하게 실수(float)로 변환합니다."""
    if pd.isna(value):
        return 0.0
    text = str(value).replace(",", "").strip()
    if not text or text == "-":
        return 0.0
    try:
        return float(text)
    except ValueError:
        match = re.search(r"-?\d+(?:\.\d+)?", text)
        return float(match.group()) if match else 0.0


def _pick_column(df: pd.DataFrame, candidates: List[str], default_value="") -> pd.Series:
    """PublicDataReader/국토부 OpenAPI 버전별 상이한 컬럼명 후보 중 실제 존재하는 컬럼을 선택합니다."""
    for col in candidates:
        if col in df.columns:
            return df[col]
    return pd.Series([default_value] * len(df), index=df.index)


# ====================================================================
# 4. 전국 법정동(시군구 5자리) 코드 로딩 및 권역 프리셋 필터링
# ====================================================================

def normalize_sigungu_codes(codes: Optional[Iterable[object]]) -> List[str]:
    """
    시·군·구 코드 목록을 중복 제거된 5자리 문자열 리스트로 정규화합니다.
    (예: '1162010100' -> '11620', 11620 -> '11620')
    """
    if codes is None:
        return []
    normalized: List[str] = []
    seen = set()
    for raw in codes:
        if raw is None or (isinstance(raw, float) and np.isnan(raw)):
            continue
        text = str(raw).strip()
        if not text or text.lower() in ("nan", "none"):
            continue
        code5 = text[:5].zfill(5)
        if code5 not in seen:
            seen.add(code5)
            normalized.append(code5)
    return normalized


def extract_selected_codes(target_sigungu_df: Optional[pd.DataFrame]) -> List[str]:
    """대상 시·군·구 DataFrame에서 정규화된 5자리 시·군·구 코드 리스트를 추출합니다."""
    if target_sigungu_df is None or target_sigungu_df.empty or "시군구코드" not in target_sigungu_df.columns:
        return []
    return normalize_sigungu_codes(target_sigungu_df["시군구코드"].dropna().tolist())


def filter_df_by_sigungu_codes(
    df: Optional[pd.DataFrame],
    selected_codes: Optional[Iterable[object]],
) -> pd.DataFrame:
    """
    반환/캐시 로드된 DataFrame에 대해 현재 선택된 `selected_codes`(5자리)에 해당하는
    시·군·구 데이터만 남기도록 `.isin(selected_codes)` 후처리 필터링을 강제 수행합니다.
    """
    if df is None:
        return pd.DataFrame()
    if df.empty or selected_codes is None:
        return df.copy()
    if "시군구코드" not in df.columns:
        return df.copy()

    code_set = set(normalize_sigungu_codes(selected_codes))
    if not code_set:
        return df.iloc[0:0].copy().reset_index(drop=True)

    filtered = df.copy()
    filtered["시군구코드"] = (
        filtered["시군구코드"].astype(str).str.strip().str[:5].str.zfill(5)
    )
    return filtered[filtered["시군구코드"].isin(code_set)].copy().reset_index(drop=True)


def _get_fallback_sigungu_df() -> pd.DataFrame:
    """오프라인 또는 외부 코드 조회 실패 시 내장 시군구 코드 테이블을 반환합니다."""
    return pd.DataFrame(FALLBACK_SIGUNGU_LIST, columns=["시군구코드", "시도명", "시군구명"])


def load_sigungu_codes(cache_dir: Path = DEFAULT_CACHE_DIR, force_refresh: bool = False) -> pd.DataFrame:
    """
    PublicDataReader.code_bdong()으로 전국 유효 시군구 5자리 코드 목록을 불러오고
    `./cache/sigungu_codes.csv`에 캐싱합니다.
    """
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_path = cache_dir / "sigungu_codes.csv"

    if cache_path.exists() and not force_refresh:
        try:
            cached = pd.read_csv(cache_path, dtype={"시군구코드": str})
            if {"시군구코드", "시도명", "시군구명"}.issubset(cached.columns) and len(cached) > 0:
                cached["시군구코드"] = cached["시군구코드"].astype(str).str.strip().str[:5].str.zfill(5)
                cached["시도명"] = cached["시도명"].astype(str).str.strip()
                cached["시군구명"] = cached["시군구명"].astype(str).str.strip()
                return cached
        except Exception:
            pass

    if pdr is None:
        return _get_fallback_sigungu_df()

    try:
        raw_bdong = pdr.code_bdong()
        if raw_bdong is None or raw_bdong.empty:
            return _get_fallback_sigungu_df()

        df = raw_bdong.copy()

        # 말소(폐지)된 과거 행정구역 제거
        for col in ("말소일자", "폐지일자", "폐지여부"):
            if col in df.columns:
                if col == "폐지여부":
                    df = df[df[col].astype(str).str.strip().isin(["존재", "", "nan", "None"])]
                else:
                    df = df[df[col].isna() | (df[col].astype(str).str.strip().isin(["", "nan", "None"]))]

        # 시군구 5자리 코드 추출
        if "시군구코드" in df.columns:
            df["시군구코드"] = df["시군구코드"].astype(str).str.strip().str[:5]
        elif "법정동코드" in df.columns:
            df["시군구코드"] = df["법정동코드"].astype(str).str.strip().str[:5]
        else:
            return _get_fallback_sigungu_df()

        if "시도명" not in df.columns or "시군구명" not in df.columns:
            return _get_fallback_sigungu_df()

        df["시도명"] = df["시도명"].astype(str).str.strip()
        df["시군구명"] = df["시군구명"].fillna("").astype(str).str.strip()

        # 5자리 숫자 코드 중 시도 대표코드(끝 3자리 '000') 제외
        df = df[df["시군구코드"].str.match(r"^\d{5}$", na=False)]
        df = df[~df["시군구코드"].str.endswith("000")]

        # 세종특별자치시(36110) 특수 행정구역명 보정
        sejong_mask = (df["시군구코드"] == "36110") & (df["시군구명"].isin(["", "nan"]))
        df.loc[sejong_mask, "시군구명"] = "세종시"

        # 시군구명이 비어있는 상위 행정단위 행 제외
        df = df[~df["시군구명"].isin(["", "nan", "None"])]

        sigungu_df = (
            df[["시군구코드", "시도명", "시군구명"]]
            .drop_duplicates(subset=["시군구코드"])
            .sort_values(["시도명", "시군구명"])
            .reset_index(drop=True)
        )

        # 경기도 수원시(41110)처럼 하위에 구(41111, 41113, 41115, 41117)가 존재하는
        # '구 설치 시'의 상위 통합 코드(끝자리 0)는 중복 호출을 막기 위해 제외
        # (예: 수원시 장안구/권선구/팔달구/영통구가 있으면 '수원시' 자체 코드는 API에 별도 데이터가 없거나 중복됨)
        has_gu_prefixes = set(
            sigungu_df.loc[sigungu_df["시군구명"].str.contains(" "), "시군구코드"].str[:4]
        )
        parent_city_mask = (
            sigungu_df["시군구코드"].str[:4].isin(has_gu_prefixes)
            & sigungu_df["시군구코드"].str.endswith("0")
            & (~sigungu_df["시군구명"].str.contains(" "))
        )
        sigungu_df = sigungu_df[~parent_city_mask].reset_index(drop=True)

        if sigungu_df.empty:
            return _get_fallback_sigungu_df()

        sigungu_df.to_csv(cache_path, index=False, encoding="utf-8-sig")
        return sigungu_df

    except Exception:
        return _get_fallback_sigungu_df()


def filter_sigungu_by_region(
    sigungu_df: pd.DataFrame,
    region_mode: str,
    selected_sub_regions: Optional[List[str]] = None,
    selected_sidos: Optional[List[str]] = None,
) -> Tuple[pd.DataFrame, str, str]:
    """
    사용자가 선택한 권역 프리셋(수도권 / 5대 광역시 / 지방 권역 / 개별 시·도)에 맞는
    시·군·구 DataFrame만 필터링하여 반환합니다.

    Returns:
        (대상 시군구 DataFrame, 캐시용 권역키, 화면 표시용 권역명)
    """
    target_sidos: List[str] = []
    display_label = region_mode

    if region_mode == MODE_CAPITAL:
        target_sidos = CAPITAL_SIDOS
        display_label = "수도권 (서울·경기·인천)"
    elif region_mode == MODE_METRO5:
        target_sidos = METRO5_SIDOS
        display_label = "지방 5대 광역시 (부산·대구·광주·대전·울산)"
    elif region_mode == MODE_REGIONAL:
        chosen = selected_sub_regions or []
        for grp in chosen:
            target_sidos.extend(SUB_REGION_GROUPS.get(grp, []))
        target_sidos = list(dict.fromkeys(target_sidos))
        display_label = ", ".join(chosen) if chosen else "지방 권역 미선택"
    elif region_mode == MODE_CUSTOM_SIDO:
        target_sidos = list(selected_sidos or [])
        display_label = ", ".join(target_sidos) if target_sidos else "시·도 미선택"

    region_key = build_region_cache_key(region_mode, selected_sub_regions, selected_sidos)

    if not target_sidos:
        return pd.DataFrame(columns=["시군구코드", "시도명", "시군구명"]), region_key, display_label

    filtered = sigungu_df[sigungu_df["시도명"].isin(target_sidos)].copy().reset_index(drop=True)
    filtered["시군구코드"] = filtered["시군구코드"].astype(str).str.strip().str[:5].str.zfill(5)
    return filtered, region_key, display_label


def estimate_fetch_cost(
    target_sigungu_df: pd.DataFrame,
    selected_types: List[str],
    months: int,
    region_key: str,
    cache_dir: Path = DEFAULT_CACHE_DIR,
    use_cache: bool = True,
) -> Dict[str, object]:
    """
    조회 시작 전 사용자에게 안내할 '예상 API 호출 건수'와 '예상 소요 시간(초)'을 사전 계산합니다.
    이미 `./cache/{권역명}_{유형}_{년월}.csv` 캐시가 존재하는 조합은 호출 건수에서 제외합니다.
    """
    ym_list = get_recent_year_months(months)
    n_sigungu = len(target_sigungu_df)
    total_pairs = len(selected_types) * len(ym_list)

    cached_pairs = 0
    uncached_pairs = 0
    for type_code in selected_types:
        for ym in ym_list:
            cache_path = get_region_cache_path(cache_dir, region_key, type_code, ym)
            if use_cache and cache_path.exists():
                cached_pairs += 1
            else:
                uncached_pairs += 1

    # 신규 API 호출 건수 = 캐시 미적중 (유형 x 연월) 수 * 대상 시군구 수
    estimated_api_calls = uncached_pairs * n_sigungu
    total_possible_calls = total_pairs * n_sigungu

    # 병렬 스레드(MAX_WORKERS=5) 기준 예상 소요 시간 계산
    # (호출 1건당 평균 응답 약 0.7초 / 5병렬 = 약 0.16초, 캐시 전용 시 0.1초)
    if estimated_api_calls == 0:
        estimated_seconds = 0.1 if total_pairs > 0 else 0.0
    else:
        estimated_seconds = max(1.5, round((estimated_api_calls / MAX_WORKERS) * 0.75 + 0.8, 1))

    return {
        "n_sigungu": n_sigungu,
        "total_possible_calls": total_possible_calls,
        "estimated_api_calls": estimated_api_calls,
        "cached_files": cached_pairs,
        "uncached_files": uncached_pairs,
        "estimated_seconds": estimated_seconds,
        "ym_list": ym_list,
    }


# ====================================================================
# 5. API 인증키 검증 및 XML 오류 코드 파싱
# ====================================================================

def _inspect_xml_error(xml_text: str, api_label: str) -> None:
    """
    공공데이터포털 XML 응답에서 오류 코드를 확인하여
    인증키 오류 또는 일일 트래픽 초과 시 한국어 안내 예외를 발생시킵니다.
    """
    if not xml_text:
        return

    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError:
        upper = xml_text.upper()
        if "LIMITED_NUMBER_OF_SERVICE_REQUESTS_EXCEEDS_ERROR" in upper:
            raise ApiTrafficLimitError(
                f"[{api_label}] 공공데이터포털 일일 트래픽 한도를 초과했습니다. "
                "내일 자정(00:00) 이후 초기화되며, 이미 캐싱된 권역은 즉시 조회 가능합니다."
            )
        if "SERVICE_KEY_IS_NOT_REGISTERED_ERROR" in upper or "SERVICE_ACCESS_DENIED" in upper:
            raise ApiAuthError(
                f"[{api_label}] API 인증키가 올바르지 않거나 해당 서비스 활용 신청이 승인되지 않았습니다."
            )
        return

    result_code = (
        root.findtext(".//resultCode")
        or root.findtext(".//returnReasonCode")
        or ""
    ).strip()
    result_msg = (
        root.findtext(".//resultMsg")
        or root.findtext(".//returnAuthMsg")
        or root.findtext(".//errMsg")
        or ""
    ).strip()

    if result_code in ("", "00", "000"):
        return

    if result_code == "22" or "LIMITED_NUMBER" in result_msg.upper():
        raise ApiTrafficLimitError(
            f"[{api_label}] 공공데이터포털 일일 호출 트래픽 한도를 초과하여 수집을 안전하게 중단했습니다.\n"
            f"- 서버 응답: ({result_code}) {result_msg}\n"
            "- 안내: 조회 권역을 더 좁게 선택하거나(예: 개별 시·도), 이미 캐싱된 권역을 이용해 주세요."
        )

    if result_code in ("20", "30", "31", "32") or "SERVICE_KEY" in result_msg.upper() or "ACCESS_DENIED" in result_msg.upper():
        raise ApiAuthError(
            f"[{api_label}] API 인증키 오류 또는 해당 OpenAPI 활용 신청 미완료 상태입니다.\n"
            f"- 서버 응답: ({result_code}) {result_msg}\n"
            "- 점검 항목:\n"
            "  1) 공공데이터포털 마이페이지의 '일반 인증키(Decoding)'를 정확히 입력했는지 확인하세요.\n"
            "  2) 아파트·연립다세대·오피스텔 3종 전월세 실거래가 API를 모두 '활용신청' 했는지 확인하세요.\n"
            "  3) 방금 활용신청을 완료했다면 키 동기화까지 최대 1~2시간 소요될 수 있습니다."
        )

    raise ApiRequestError(f"[{api_label}] 공공데이터 API 응답 오류: ({result_code}) {result_msg}")


def validate_api_key(api_key: str, selected_types: List[str], test_ym: str) -> None:
    """
    병렬 대량 호출을 시작하기 전 선택된 유형별 API에 1건씩 경량 테스트 요청을 보내
    인증키·활용신청·트래픽 잔여 상태를 사전에 점검합니다.
    """
    decoded_key = normalize_service_key(api_key)
    if not decoded_key or "여기에_" in decoded_key:
        raise ApiAuthError(
            "공공데이터포털 인증키(Decoding Key)가 입력되지 않았습니다.\n"
            "사이드바에 인증키를 입력하시거나, API 키 없이 '샘플 데이터로 미리보기' 버튼을 눌러보세요!"
        )

    for type_code in selected_types:
        meta = PROPERTY_TYPES[type_code]
        params = {
            "serviceKey": decoded_key,
            "LAWD_CD": "11110",  # 서울 종로구 테스트 코드
            "DEAL_YMD": test_ym,
            "pageNo": 1,
            "numOfRows": 1,
        }
        try:
            resp = requests.get(meta["endpoint"], params=params, timeout=15)
        except requests.exceptions.Timeout as exc:
            raise ApiRequestError(
                f"[{meta['api_name']}] 공공데이터포털 서버 응답 시간 초과입니다. 잠시 후 다시 시도해 주세요."
            ) from exc
        except requests.exceptions.RequestException as exc:
            raise ApiRequestError(
                f"[{meta['api_name']}] 네트워크 연결에 실패했습니다. 인터넷 상태를 확인해 주세요.\n상세: {exc}"
            ) from exc

        if resp.status_code in (401, 403):
            raise ApiAuthError(
                f"[{meta['api_name']}] 인증 거부 (HTTP {resp.status_code}). 인증키와 활용 신청 상태를 확인하세요."
            )
        if resp.status_code == 429:
            raise ApiTrafficLimitError(
                f"[{meta['api_name']}] 단시간 요청 한도 초과 (HTTP 429). 잠시 후 다시 시도해 주세요."
            )

        _inspect_xml_error(resp.text, meta["api_name"])


# ====================================================================
# 6. 병렬 고속 실거래가 API 호출 및 권역별 CSV 캐싱
# ====================================================================

def _fetch_via_direct_requests(
    decoded_key: str,
    type_code: str,
    sigungu_code: str,
    ym: str,
) -> pd.DataFrame:
    """
    공식 국토교통부 OpenAPI 엔드포인트에 직접 XML 요청을 보내 전월세 데이터를 조회합니다.
    (PublicDataReader가 빈 응답을 반환하거나 오류 코드를 삼킬 때 교차 검증/보조 역할 수행)
    """
    meta = PROPERTY_TYPES[type_code]
    all_rows: List[Dict[str, str]] = []
    page_no = 1
    num_of_rows = 1000

    while True:
        params = {
            "serviceKey": decoded_key,
            "LAWD_CD": sigungu_code,
            "DEAL_YMD": ym,
            "pageNo": page_no,
            "numOfRows": num_of_rows,
        }
        try:
            resp = requests.get(meta["endpoint"], params=params, timeout=20)
        except requests.exceptions.RequestException as exc:
            raise ApiRequestError(f"[{meta['api_name']}] 네트워크 오류: {exc}") from exc

        _inspect_xml_error(resp.text, meta["api_name"])

        try:
            root = ET.fromstring(resp.text)
        except ET.ParseError:
            break

        items = root.findall(".//item")
        if not items:
            break

        for item in items:
            all_rows.append({child.tag: (child.text or "").strip() for child in item})

        total_count_text = root.findtext(".//totalCount") or "0"
        try:
            total_count = int(total_count_text)
        except ValueError:
            total_count = len(all_rows)

        if len(all_rows) >= total_count or len(items) < num_of_rows:
            break
        page_no += 1

    return pd.DataFrame(all_rows)


def _normalize_raw_dataframe(
    raw_df: pd.DataFrame,
    type_code: str,
    sido_name: str,
    sigungu_name: str,
    sigungu_code: str,
    ym: str,
) -> pd.DataFrame:
    """아파트/빌라/오피스텔 3종 원본 DataFrame 컬럼을 표준 스키마(STANDARD_COLUMNS)로 통일합니다."""
    if raw_df is None or raw_df.empty:
        return pd.DataFrame(columns=STANDARD_COLUMNS)

    meta = PROPERTY_TYPES[type_code]
    df = raw_df.copy()

    dong_series = _pick_column(df, ["법정동", "umdNm", "동"], default_value="미상").astype(str).str.strip()
    name_series = _pick_column(
        df,
        ["아파트", "aptNm", "연립다세대", "mhouseNm", "단지", "offiNm", "건물명"],
        default_value="-",
    ).astype(str).str.strip()
    area_series = _pick_column(df, ["전용면적", "excluUseAr", "exclUseAr"], default_value=0.0).apply(_to_float)
    deposit_series = _pick_column(df, ["보증금액", "보증금", "deposit"], default_value=0.0).apply(_to_float)
    rent_series = _pick_column(df, ["월세금액", "월세", "monthlyRent"], default_value=0.0).apply(_to_float)
    day_series = _pick_column(df, ["일", "dealDay"], default_value=1).apply(lambda v: int(_to_float(v)) or 1)
    floor_series = _pick_column(df, ["층", "floor"], default_value="").astype(str).str.strip()
    build_year_series = _pick_column(df, ["건축년도", "buildYear"], default_value=0).apply(lambda v: int(_to_float(v)))

    normalized = pd.DataFrame(
        {
            "시도명": sido_name,
            "시군구명": sigungu_name,
            "시군구코드": str(sigungu_code).zfill(5),
            "법정동": dong_series.replace({"": "미상", "nan": "미상"}),
            "유형코드": type_code,
            "부동산유형": meta["label"],
            "단지명": name_series.replace({"": "-", "nan": "-"}),
            "전용면적": area_series.round(2),
            "보증금": deposit_series.round(0).astype(int),
            "월세": rent_series.round(0).astype(int),
            "거래년월": str(ym),
            "거래일": day_series,
            "층": floor_series,
            "건축년도": build_year_series,
        }
    )
    return normalized[normalized["전용면적"] > 0].reset_index(drop=True)


def _fetch_single_sigungu_worker(
    decoded_key: str,
    type_code: str,
    sido_name: str,
    sigungu_name: str,
    sigungu_code: str,
    ym: str,
    stop_event: threading.Event,
) -> pd.DataFrame:
    """
    ThreadPoolExecutor 워커 스레드에서 실행되는 단일 시·군·구 API 조회 함수입니다.
    - 다른 스레드에서 치명적 오류(인증/트래픽 초과)가 발생해 `stop_event`가 설정되면 즉시 중단합니다.
    - 스레드 안전성을 위해 각 호출이 독립적으로 PublicDataReader / requests를 사용합니다.
    """
    if stop_event.is_set():
        return pd.DataFrame(columns=STANDARD_COLUMNS)

    meta = PROPERTY_TYPES[type_code]
    raw_df = pd.DataFrame()
    pdr_succeeded = False

    # 1) PublicDataReader 우선 호출
    if TransactionPrice is not None:
        try:
            client = TransactionPrice(decoded_key)
            res = client.get_data(
                property_type=meta["pdr_type"],
                trade_type="전월세",
                sigungu_code=sigungu_code,
                year_month=ym,
            )
            if isinstance(res, pd.DataFrame) and not res.empty:
                raw_df = res
                pdr_succeeded = True
        except Exception as exc:
            msg = str(exc).upper()
            if "LIMITED_NUMBER" in msg or "22" in msg:
                stop_event.set()
                raise ApiTrafficLimitError(f"[{meta['api_name']}] 일일 트래픽 초과: {exc}") from exc
            if "SERVICE_KEY" in msg or "ACCESS_DENIED" in msg:
                stop_event.set()
                raise ApiAuthError(f"[{meta['api_name']}] 인증키 오류: {exc}") from exc

    # 2) PublicDataReader 응답이 비어있으면 공식 엔드포인트 직접 호출로 교차 검증
    if not pdr_succeeded and not stop_event.is_set():
        try:
            raw_df = _fetch_via_direct_requests(
                decoded_key=decoded_key,
                type_code=type_code,
                sigungu_code=sigungu_code,
                ym=ym,
            )
        except (ApiAuthError, ApiTrafficLimitError):
            stop_event.set()
            raise

    return _normalize_raw_dataframe(
        raw_df=raw_df,
        type_code=type_code,
        sido_name=sido_name,
        sigungu_name=sigungu_name,
        sigungu_code=sigungu_code,
        ym=ym,
    )


def fetch_region_rent_data_parallel(
    api_key: str,
    target_sigungu_df: pd.DataFrame,
    selected_types: List[str],
    months: int,
    region_key: str,
    cache_dir: Path = DEFAULT_CACHE_DIR,
    use_cache: bool = True,
    max_workers: int = MAX_WORKERS,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    selected_codes: Optional[List[str]] = None,
) -> Tuple[pd.DataFrame, Dict[str, object]]:
    """
    선택한 권역의 실거래가 데이터를 `ThreadPoolExecutor(max_workers=5)`로 병렬 고속 수집하고
    `./cache/{권역명}_{유형}_{년월}.csv` 형태로 자동 캐싱합니다.

    - 캐시 적중 시 API 호출 없이 즉시 CSV를 불러오며, 로드 직후 `selected_codes`로
      후처리 필터링(`.isin(selected_codes)`)을 강제 적용합니다.
    - 인증키 오류·트래픽 초과 발생 시 즉시 모든 병렬 작업을 안전하게 중단합니다.
    """
    if not selected_types:
        raise ValueError("최소 1개 이상의 부동산 유형을 선택해 주세요.")

    effective_codes = (
        normalize_sigungu_codes(selected_codes)
        if selected_codes is not None
        else extract_selected_codes(target_sigungu_df)
    )
    filtered_target_df = filter_df_by_sigungu_codes(target_sigungu_df, effective_codes)
    if filtered_target_df.empty or not effective_codes:
        raise ValueError("선택된 권역에 해당하는 시·군·구가 없습니다.")

    start_time = time.perf_counter()
    decoded_key = normalize_service_key(api_key)
    ym_list = get_recent_year_months(months)

    # (유형, 연월) 조합별로 캐시 히트 여부 사전 분류
    cached_pairs: List[Tuple[str, str, Path]] = []
    uncached_pairs: List[Tuple[str, str, Path]] = []

    for type_code in selected_types:
        for ym in ym_list:
            c_path = get_region_cache_path(cache_dir, region_key, type_code, ym)
            if use_cache and c_path.exists():
                cached_pairs.append((type_code, ym, c_path))
            else:
                uncached_pairs.append((type_code, ym, c_path))

    # 진행률 총 단계 수 계산 (캐시 파일 1개 = 1단계, 신규 API 호출 1건 = 1단계)
    n_sigungu = len(filtered_target_df)
    total_steps = len(cached_pairs) + len(uncached_pairs) * n_sigungu
    completed_steps = 0

    frames: List[pd.DataFrame] = []
    cache_hit_files = 0
    api_call_count = 0

    # 1) 캐시 적중 파일은 API 호출 없이 초고속 로드 + selected_codes 후처리 필터링 강제 적용
    for type_code, ym, c_path in cached_pairs:
        type_label = PROPERTY_TYPES[type_code]["short_label"]
        if progress_callback:
            progress_callback(
                completed_steps,
                max(total_steps, 1),
                f"⚡ 로컬 캐시 즉시 로드: {region_key} · {type_label} · {ym[:4]}.{ym[4:]}",
            )
        try:
            cached_df = pd.read_csv(c_path, dtype={"시군구코드": str, "거래년월": str, "층": str})
            if set(STANDARD_COLUMNS).issubset(cached_df.columns):
                cached_filtered = filter_df_by_sigungu_codes(
                    cached_df[STANDARD_COLUMNS], effective_codes
                )
                if not cached_filtered.empty:
                    frames.append(cached_filtered)
                cache_hit_files += 1
                completed_steps += 1
                continue
        except Exception:
            # 캐시 파일 손상 시 신규 수집 목록으로 자동 전환
            pass

        uncached_pairs.append((type_code, ym, c_path))
        total_steps += n_sigungu - 1

    # 2) 캐시에 없는 (유형, 연월) 조합은 사전 키 검증 후 ThreadPoolExecutor(max_workers=5)로 병렬 수집
    if uncached_pairs:
        needed_types = list(dict.fromkeys([t for t, _, _ in uncached_pairs]))
        if progress_callback:
            progress_callback(
                completed_steps,
                max(total_steps, 1),
                "🔑 공공데이터포털 인증키 및 3종 오픈API 권한을 사전 점검하는 중...",
            )
        validate_api_key(decoded_key, needed_types, ym_list[-1])

        stop_event = threading.Event()
        sigungu_records = filtered_target_df.to_dict("records")

        for type_code, ym, c_path in uncached_pairs:
            type_label = PROPERTY_TYPES[type_code]["short_label"]
            pair_frames: List[pd.DataFrame] = []

            with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
                future_to_meta = {
                    executor.submit(
                        _fetch_single_sigungu_worker,
                        decoded_key,
                        type_code,
                        str(rec["시도명"]),
                        str(rec["시군구명"]),
                        str(rec["시군구코드"]).zfill(5),
                        ym,
                        stop_event,
                    ): rec
                    for rec in sigungu_records
                }

                for future in concurrent.futures.as_completed(future_to_meta):
                    rec = future_to_meta[future]
                    try:
                        part_df = future.result()
                    except (ApiAuthError, ApiTrafficLimitError, ApiRequestError):
                        # 치명적 오류 발생 시 대기 중인 작업 즉시 취소 후 예외 전파
                        stop_event.set()
                        for pending in future_to_meta:
                            pending.cancel()
                        raise

                    api_call_count += 1
                    completed_steps += 1
                    if not part_df.empty:
                        pair_frames.append(part_df)

                    if progress_callback:
                        progress_callback(
                            completed_steps,
                            max(total_steps, 1),
                            f"🚀 병렬 고속 수집 ({max_workers}스레드) | {rec['시도명']} {rec['시군구명']} · {type_label} · {ym[:4]}.{ym[4:]}",
                        )

            # (권역, 유형, 연월) 단위로 통합하여 `./cache/{권역명}_{유형}_{년월}.csv`에 자동 캐싱
            pair_combined = (
                pd.concat(pair_frames, ignore_index=True)
                if pair_frames
                else pd.DataFrame(columns=STANDARD_COLUMNS)
            )
            pair_combined = filter_df_by_sigungu_codes(pair_combined, effective_codes)
            pair_combined.to_csv(c_path, index=False, encoding="utf-8-sig")
            if not pair_combined.empty:
                frames.append(pair_combined)

    elapsed_sec = round(time.perf_counter() - start_time, 2)
    if progress_callback:
        progress_callback(max(total_steps, 1), max(total_steps, 1), f"✅ 데이터 수집 완료! (소요 시간: {elapsed_sec}초)")

    combined = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=STANDARD_COLUMNS)
    # 최종 반환 전 선택 권역 시·군·구 코드 기준 후처리 필터링 한 번 더 강제 적용
    combined = filter_df_by_sigungu_codes(combined, effective_codes)
    stats = {
        "region_key": region_key,
        "selected_codes": effective_codes,
        "sigungu_count": n_sigungu,
        "cache_hit_files": cache_hit_files,
        "api_calls": api_call_count,
        "total_rows": len(combined),
        "elapsed_sec": elapsed_sec,
        "start_ym": ym_list[0],
        "end_ym": ym_list[-1],
        "is_sample": False,
    }
    return combined, stats


def load_cached_region_rent_data(
    target_sigungu_df: pd.DataFrame,
    selected_types: List[str],
    months: int,
    region_key: str,
    selected_codes: Optional[List[str]] = None,
    cache_dir: Path = DEFAULT_CACHE_DIR,
) -> Tuple[Optional[pd.DataFrame], Optional[Dict[str, object]]]:
    """
    외부 API를 일절 호출하지 않고 로컬 `./cache/{권역명}_{유형}_{년월}.csv` 캐시가
    100% 존재하는 경우에만 즉시 로드하며, 로드 직후 `selected_codes` 후처리 필터링을 강제 적용합니다.
    캐시가 하나라도 없거나 손상된 경우 `(None, None)`을 반환합니다.
    """
    effective_codes = (
        normalize_sigungu_codes(selected_codes)
        if selected_codes is not None
        else extract_selected_codes(target_sigungu_df)
    )
    if not selected_types or not effective_codes:
        return None, None

    start_time = time.perf_counter()
    ym_list = get_recent_year_months(months)
    frames: List[pd.DataFrame] = []
    cache_hit_files = 0

    for type_code in selected_types:
        for ym in ym_list:
            c_path = get_region_cache_path(cache_dir, region_key, type_code, ym)
            if not c_path.exists():
                return None, None
            try:
                cached_df = pd.read_csv(c_path, dtype={"시군구코드": str, "거래년월": str, "층": str})
                if not set(STANDARD_COLUMNS).issubset(cached_df.columns):
                    return None, None
                cached_filtered = filter_df_by_sigungu_codes(
                    cached_df[STANDARD_COLUMNS], effective_codes
                )
                if not cached_filtered.empty:
                    frames.append(cached_filtered)
                cache_hit_files += 1
            except Exception:
                return None, None

    combined = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=STANDARD_COLUMNS)
    combined = filter_df_by_sigungu_codes(combined, effective_codes)
    elapsed_sec = round(time.perf_counter() - start_time, 2)
    stats = {
        "region_key": region_key,
        "selected_codes": effective_codes,
        "sigungu_count": len(effective_codes),
        "cache_hit_files": cache_hit_files,
        "api_calls": 0,
        "total_rows": len(combined),
        "elapsed_sec": elapsed_sec,
        "start_ym": ym_list[0],
        "end_ym": ym_list[-1],
        "is_sample": False,
    }
    return combined, stats


# ====================================================================
# 7. 로컬 캐시 현황 조회 및 초기화 유틸리티
# ====================================================================

def get_cache_stats(cache_dir: Path = DEFAULT_CACHE_DIR) -> Dict[str, object]:
    """`./cache/` 폴더에 저장된 권역별 실거래가 CSV 캐시 파일 목록과 개수를 반환합니다."""
    if not cache_dir.exists():
        return {"total": 0, "files": []}

    # sigungu_codes.csv를 제외한 `{권역명}_{유형}_{년월}.csv` 파일만 집계
    csv_files = sorted(
        p.name for p in cache_dir.glob("*_*_*.csv") if p.name != "sigungu_codes.csv"
    )
    return {"total": len(csv_files), "files": csv_files}


def clear_cache(cache_dir: Path = DEFAULT_CACHE_DIR) -> int:
    """`./cache/` 폴더에 저장된 실거래가 CSV 캐시 파일을 모두 삭제합니다."""
    if not cache_dir.exists():
        return 0
    removed = 0
    for csv_file in cache_dir.glob("*_*_*.csv"):
        if csv_file.name == "sigungu_codes.csv":
            continue
        try:
            csv_file.unlink()
            removed += 1
        except OSError:
            pass
    return removed


# ====================================================================
# 8. 수도권 · 5대 광역시 · 지방 권역 샘플 데이터 생성기 (API 키 없이 즉시 체험)
# ====================================================================

# (시군구코드, 시도명, 시군구명, 읍면동 리스트, 기준월거래량, 월세비중, 기준월세, 증감추세, 유형비중[A01,C03,D02])
_SAMPLE_REGION_PROFILES = [
    # --- 수도권 (서울특별시) ---
    ("11620", "서울특별시", "관악구", ["신림동", "봉천동", "남현동"], 260, 0.79, 67, 0.15, [0.18, 0.42, 0.40]),
    ("11500", "서울특별시", "강서구", ["화곡동", "마곡동", "등촌동", "염창동"], 240, 0.73, 69, 0.12, [0.22, 0.34, 0.44]),
    ("11560", "서울특별시", "영등포구", ["당산동", "신길동", "영등포동", "대림동"], 210, 0.75, 76, 0.13, [0.20, 0.28, 0.52]),
    ("11440", "서울특별시", "마포구", ["서교동", "공덕동", "망원동", "합정동"], 185, 0.77, 85, 0.09, [0.16, 0.39, 0.45]),
    ("11230", "서울특별시", "동대문구", ["장안동", "전농동", "회기동", "휘경동"], 175, 0.74, 65, 0.16, [0.24, 0.36, 0.40]),
    ("11215", "서울특별시", "광진구", ["화양동", "구의동", "자양동", "군자동"], 170, 0.76, 74, 0.08, [0.15, 0.43, 0.42]),
    ("11530", "서울특별시", "구로구", ["구로동", "신도림동", "개봉동"], 160, 0.72, 62, 0.10, [0.26, 0.34, 0.40]),
    ("11545", "서울특별시", "금천구", ["가산동", "독산동", "시흥동"], 158, 0.80, 64, 0.18, [0.18, 0.32, 0.50]),
    ("11710", "서울특별시", "송파구", ["잠실동", "문정동", "석촌동", "가락동"], 195, 0.66, 86, 0.05, [0.25, 0.35, 0.40]),
    ("11350", "서울특별시", "노원구", ["상계동", "중계동", "공릉동"], 155, 0.63, 57, 0.04, [0.58, 0.24, 0.18]),
    # --- 수도권 (경기도) ---
    ("41115", "경기도", "수원시 팔달구", ["인계동", "매교동", "우만동"], 185, 0.76, 59, 0.14, [0.22, 0.30, 0.48]),
    ("41117", "경기도", "수원시 영통구", ["영통동", "매탄동", "이의동"], 175, 0.71, 65, 0.10, [0.35, 0.20, 0.45]),
    ("41135", "경기도", "성남시 분당구", ["정자동", "서현동", "야탑동"], 165, 0.67, 79, 0.07, [0.32, 0.18, 0.50]),
    ("41192", "경기도", "부천시 원미구", ["중동", "상동", "심곡동", "역곡동"], 190, 0.72, 55, 0.09, [0.24, 0.40, 0.36]),
    ("41590", "경기도", "화성시", ["반송동", "청계동", "병점동", "향남읍"], 200, 0.70, 58, 0.18, [0.42, 0.20, 0.38]),
    ("41220", "경기도", "평택시", ["비전동", "고덕동", "서정동"], 155, 0.74, 56, 0.15, [0.38, 0.24, 0.38]),
    ("41273", "경기도", "안산시 단원구", ["고잔동", "선부동", "원곡동"], 150, 0.75, 52, 0.08, [0.28, 0.38, 0.34]),
    ("41173", "경기도", "안양시 동안구", ["비산동", "호계동", "평촌동"], 140, 0.65, 61, 0.06, [0.44, 0.24, 0.32]),
    # --- 수도권 (인천광역시) ---
    ("28177", "인천광역시", "미추홀구", ["주안동", "숭의동", "용현동"], 185, 0.73, 49, 0.13, [0.28, 0.42, 0.30]),
    ("28237", "인천광역시", "부평구", ["부평동", "갈산동", "삼산동"], 175, 0.71, 51, 0.10, [0.34, 0.36, 0.30]),
    ("28200", "인천광역시", "남동구", ["구월동", "간석동", "논현동"], 160, 0.69, 52, 0.07, [0.36, 0.32, 0.32]),
    # --- 지방 5대 광역시 (부산·대구·대전·광주·울산) ---
    ("26230", "부산광역시", "부산진구", ["부전동", "전포동", "개금동", "가야동"], 195, 0.77, 56, 0.15, [0.30, 0.22, 0.48]),
    ("26500", "부산광역시", "수영구", ["광안동", "민락동", "남천동"], 155, 0.75, 60, 0.12, [0.28, 0.24, 0.48]),
    ("26350", "부산광역시", "해운대구", ["우동", "좌동", "중동"], 160, 0.70, 63, 0.06, [0.36, 0.20, 0.44]),
    ("26290", "부산광역시", "남구", ["대연동", "용호동", "문현동"], 145, 0.74, 53, 0.11, [0.34, 0.26, 0.40]),
    ("27290", "대구광역시", "달서구", ["성당동", "감삼동", "상인동"], 160, 0.69, 48, 0.08, [0.48, 0.26, 0.26]),
    ("27260", "대구광역시", "수성구", ["범어동", "황금동", "지산동"], 140, 0.66, 56, 0.05, [0.46, 0.22, 0.32]),
    ("27110", "대구광역시", "중구", ["동성로", "대신동", "남산동"], 135, 0.78, 54, 0.14, [0.26, 0.20, 0.54]),
    ("30170", "대전광역시", "서구", ["둔산동", "탄방동", "갈마동"], 175, 0.76, 53, 0.13, [0.36, 0.24, 0.40]),
    ("30200", "대전광역시", "유성구", ["봉명동", "궁동", "관평동"], 165, 0.78, 57, 0.17, [0.32, 0.20, 0.48]),
    ("30140", "대전광역시", "중구", ["은행동", "선화동", "태평동"], 120, 0.72, 47, 0.09, [0.38, 0.28, 0.34]),
    ("29140", "광주광역시", "서구", ["치평동", "쌍촌동", "화정동"], 155, 0.74, 50, 0.11, [0.38, 0.22, 0.40]),
    ("29170", "광주광역시", "북구", ["용봉동", "전남대인근", "운암동"], 150, 0.76, 46, 0.12, [0.40, 0.26, 0.34]),
    ("29200", "광주광역시", "광산구", ["수완동", "월곡동", "신창동"], 145, 0.73, 49, 0.14, [0.44, 0.24, 0.32]),
    ("31140", "울산광역시", "남구", ["삼산동", "달동", "무거동"], 160, 0.75, 53, 0.10, [0.36, 0.24, 0.40]),
    ("31110", "울산광역시", "중구", ["성남동", "우정동", "반구동"], 115, 0.70, 46, 0.06, [0.42, 0.30, 0.28]),
    # --- 충청/강원/영남/호남·제주권 대표 거점 ---
    ("36110", "세종특별자치시", "세종시", ["나성동", "도담동", "조치원읍"], 145, 0.74, 55, 0.15, [0.36, 0.18, 0.46]),
    ("44133", "충청남도", "천안시 서북구", ["두정동", "성정동", "불당동"], 180, 0.79, 51, 0.17, [0.40, 0.22, 0.38]),
    ("44200", "충청남도", "아산시", ["배방읍", "탕정면", "온천동"], 140, 0.76, 49, 0.16, [0.44, 0.20, 0.36]),
    ("43113", "충청북도", "청주시 흥덕구", ["복대동", "가경동", "오송읍"], 155, 0.75, 48, 0.12, [0.42, 0.24, 0.34]),
    ("51110", "강원특별자치도", "춘천시", ["퇴계동", "석사동", "효자동"], 125, 0.73, 47, 0.11, [0.46, 0.26, 0.28]),
    ("51130", "강원특별자치도", "원주시", ["무실동", "단계동", "반곡동"], 140, 0.74, 48, 0.13, [0.44, 0.22, 0.34]),
    ("51150", "강원특별자치도", "강릉시", ["교동", "포남동", "입암동"], 110, 0.71, 46, 0.08, [0.48, 0.26, 0.26]),
    ("48125", "경상남도", "창원시 마산합포구", ["월영동", "산호동", "신포동"], 130, 0.70, 45, 0.07, [0.48, 0.24, 0.28]),
    ("48250", "경상남도", "김해시", ["내동", "장유동", "삼계동"], 145, 0.72, 47, 0.11, [0.46, 0.24, 0.30]),
    ("47113", "경상북도", "포항시 북구", ["양덕동", "장성동", "죽도동"], 135, 0.73, 46, 0.09, [0.45, 0.25, 0.30]),
    ("52111", "전북특별자치도", "전주시 완산구", ["효자동", "서신동", "중화산동"], 145, 0.74, 46, 0.10, [0.46, 0.26, 0.28]),
    ("46130", "전라남도", "여수시", ["학동", "웅천동", "여서동"], 120, 0.72, 48, 0.08, [0.44, 0.24, 0.32]),
    ("50110", "제주특별자치도", "제주시", ["노형동", "연동", "이도이동"], 150, 0.78, 56, 0.12, [0.30, 0.32, 0.38]),
]

_BUILDING_PREFIXES = {
    "A01": ["주공", "현대", "래미안", "푸르지오", "e편한세상", "힐스테이트", "자이", "더샵"],
    "C03": ["행복빌라", "드림빌", "리버뷰다세대", "그린빌리지", "스카이빌", "해피하우스", "센트럴빌라"],
    "D02": ["센트럴오피스텔", "어반스테이", "더퍼스트타워", "시티뷰오피스텔", "메트로팰리스", "스테이원"],
}


def generate_sample_data(
    target_sigungu_df: pd.DataFrame,
    region_key: str,
    months: int = 2,
    selected_codes: Optional[List[str]] = None,
) -> Tuple[pd.DataFrame, Dict[str, object]]:
    """
    공공데이터 API 키 없이도 선택한 권역(수도권·5대 광역시·지방 권역·개별 시·도)의
    소형 아파트(A01)·빌라(C03)·오피스텔(D02) 분석 화면을 즉시 체험할 수 있는
    현실적인 전월세 샘플 데이터를 생성합니다.
    """
    rng = np.random.default_rng(2026)
    ym_list = get_recent_year_months(months)

    effective_codes = (
        normalize_sigungu_codes(selected_codes)
        if selected_codes is not None
        else extract_selected_codes(target_sigungu_df)
    )
    if not effective_codes:
        empty_df = pd.DataFrame(columns=STANDARD_COLUMNS)
        return empty_df, {
            "region_key": region_key,
            "selected_codes": [],
            "sigungu_count": 0,
            "cache_hit_files": 0,
            "api_calls": 0,
            "total_rows": 0,
            "elapsed_sec": 0.0,
            "start_ym": ym_list[0],
            "end_ym": ym_list[-1],
            "is_sample": True,
        }

    code_set = set(effective_codes)

    # 선택된 시·군·구 코드(`selected_codes`)에 해당하는 샘플 프로필만 엄격하게 필터링
    # (매칭이 없을 때 타 권역 전체로 폴백하지 않음)
    matched_profiles = [p for p in _SAMPLE_REGION_PROFILES if str(p[0]).zfill(5) in code_set]
    if not matched_profiles and target_sigungu_df is not None and not target_sigungu_df.empty:
        filtered_sg = filter_df_by_sigungu_codes(target_sigungu_df, effective_codes)
        for _, rec in filtered_sg.head(20).iterrows():
            code = str(rec["시군구코드"]).zfill(5)
            sido = str(rec["시도명"])
            sigungu = str(rec["시군구명"])
            matched_profiles.append(
                (code, sido, sigungu, ["중앙동", "신흥동", "역전동"], 110, 0.72, 48, 0.08, [0.40, 0.28, 0.32])
            )

    rows: List[Dict[str, object]] = []
    type_order = ["A01", "C03", "D02"]

    for code, sido, sigungu, dongs, base_cnt, rent_ratio, base_rent, trend, type_weights in matched_profiles:
        for m_idx, ym in enumerate(ym_list):
            progress = (m_idx - (len(ym_list) - 1) / 2.0) / max(len(ym_list) - 1, 1)
            month_factor = max(0.65, 1.0 + trend * progress + rng.normal(0, 0.04))
            month_total = max(20, int(base_cnt * month_factor))

            for t_idx, type_code in enumerate(type_order):
                meta = PROPERTY_TYPES[type_code]
                count = max(5, int(round(month_total * type_weights[t_idx])))

                if type_code == "A01":
                    areas = np.clip(rng.normal(52.0, 11.5, size=count), 26.0, 84.0)
                    type_rent_mult = 1.15
                    type_dep_base = 2200
                    type_rent_prob = max(0.38, rent_ratio - 0.14)
                elif type_code == "C03":
                    areas = np.clip(rng.normal(38.0, 9.5, size=count), 16.0, 65.0)
                    type_rent_mult = 0.88
                    type_dep_base = 1200
                    type_rent_prob = min(0.92, rent_ratio + 0.03)
                else:
                    areas = np.clip(rng.normal(26.5, 7.5, size=count), 14.0, 58.0)
                    type_rent_mult = 1.04
                    type_dep_base = 1000
                    type_rent_prob = min(0.95, rent_ratio + 0.10)

                is_monthly = rng.random(count) < type_rent_prob
                dong_choices = rng.choice(dongs, size=count)
                bldg_choices = rng.choice(_BUILDING_PREFIXES[type_code], size=count)
                days = rng.integers(1, 29, size=count)
                floors = rng.integers(1, 18 if type_code != "C03" else 6, size=count)
                build_years = rng.integers(1996, 2025, size=count)

                for i in range(count):
                    area = round(float(areas[i]), 2)
                    area_factor = 0.72 + (area / 50.0) * 0.45

                    if is_monthly[i]:
                        deposit = int(round(max(200, rng.normal(type_dep_base, 850)) / 100.0) * 100)
                        rent_raw = base_rent * type_rent_mult * area_factor - (deposit - 1000) * 0.004
                        monthly_rent = int(max(25, round(rent_raw + rng.normal(0, 7))))
                    else:
                        deposit = int(round(max(6000, rng.normal(type_dep_base * 11, 4500)) / 500.0) * 500)
                        monthly_rent = 0

                    rows.append(
                        {
                            "시도명": sido,
                            "시군구명": sigungu,
                            "시군구코드": str(code).zfill(5),
                            "법정동": str(dong_choices[i]),
                            "유형코드": type_code,
                            "부동산유형": meta["label"],
                            "단지명": f"{dong_choices[i]} {bldg_choices[i]}",
                            "전용면적": area,
                            "보증금": deposit,
                            "월세": monthly_rent,
                            "거래년월": ym,
                            "거래일": int(days[i]),
                            "층": str(int(floors[i])),
                            "건축년도": int(build_years[i]),
                        }
                    )

    sample_df = pd.DataFrame(rows, columns=STANDARD_COLUMNS)
    # 생성된 샘플 데이터에도 selected_codes 후처리 필터링 강제 적용
    sample_df = filter_df_by_sigungu_codes(sample_df, effective_codes)
    stats = {
        "region_key": region_key,
        "selected_codes": effective_codes,
        "sigungu_count": len(matched_profiles),
        "cache_hit_files": 0,
        "api_calls": 0,
        "total_rows": len(sample_df),
        "elapsed_sec": 0.1,
        "start_ym": ym_list[0],
        "end_ym": ym_list[-1],
        "is_sample": True,
    }
    return sample_df, stats


# ====================================================================
# 9. 2단계: TOP 20 유망 시·군·구 전용 매매 실거래가 병렬 고속 수집 및 캐싱
# ====================================================================

def get_sale_cache_path(
    cache_dir: Path,
    type_code: str,
    sigungu_code: str,
    ym: str,
) -> Path:
    """
    매매 실거래가 로컬 CSV 캐시 경로를 생성합니다.
    규격: `./cache/sale_{유형}_{시군구코드}_{년월}.csv`
    예: `./cache/sale_A01_11620_202611.csv`
    """
    cache_dir.mkdir(parents=True, exist_ok=True)
    return cache_dir / f"sale_{type_code}_{str(sigungu_code).strip().zfill(5)}_{str(ym).strip()}.csv"


def _fetch_sale_via_direct_requests(
    decoded_key: str,
    type_code: str,
    sigungu_code: str,
    ym: str,
) -> pd.DataFrame:
    """
    공식 국토교통부 매매 실거래가 OpenAPI 엔드포인트에 직접 XML 요청을 보내 데이터를 조회합니다.
    """
    meta = PROPERTY_TYPES[type_code]
    all_rows: List[Dict[str, str]] = []
    page_no = 1
    num_of_rows = 1000

    while True:
        params = {
            "serviceKey": decoded_key,
            "LAWD_CD": sigungu_code,
            "DEAL_YMD": ym,
            "pageNo": page_no,
            "numOfRows": num_of_rows,
        }
        try:
            resp = requests.get(meta["sale_endpoint"], params=params, timeout=20)
        except requests.exceptions.RequestException as exc:
            raise ApiRequestError(f"[{meta['sale_api_name']}] 네트워크 오류: {exc}") from exc

        if resp.status_code in (401, 403):
            raise ApiAuthError(f"[{meta['sale_api_name']}] 인증 거부 (HTTP {resp.status_code})")
        if resp.status_code == 429:
            raise ApiTrafficLimitError(f"[{meta['sale_api_name']}] 요청 한도 초과 (HTTP 429)")

        _inspect_xml_error(resp.text, meta["sale_api_name"])

        try:
            root = ET.fromstring(resp.text)
        except ET.ParseError:
            break

        items = root.findall(".//item")
        if not items:
            break

        for item in items:
            all_rows.append({child.tag: (child.text or "").strip() for child in item})

        total_count_text = root.findtext(".//totalCount") or "0"
        try:
            total_count = int(total_count_text)
        except ValueError:
            total_count = len(all_rows)

        if len(all_rows) >= total_count or len(items) < num_of_rows:
            break
        page_no += 1

    return pd.DataFrame(all_rows)


def _normalize_raw_sale_dataframe(
    raw_df: pd.DataFrame,
    type_code: str,
    sido_name: str,
    sigungu_name: str,
    sigungu_code: str,
    ym: str,
) -> pd.DataFrame:
    """
    아파트·연립다세대·오피스텔 3종 매매 실거래가 원본 DataFrame을
    표준 매매 스키마(SALE_STANDARD_COLUMNS)로 통일합니다.
    계약이 해제(취소)된 거래(`해제여부`/`cdealType` == 'O')는 자동으로 제외합니다.
    """
    if raw_df is None or raw_df.empty:
        return pd.DataFrame(columns=SALE_STANDARD_COLUMNS)

    meta = PROPERTY_TYPES[type_code]
    df = raw_df.copy()

    # 해제(취소)된 거래 제외
    for cancel_col in ("해제여부", "cdealType"):
        if cancel_col in df.columns:
            df = df[df[cancel_col].fillna("").astype(str).str.strip().str.upper() != "O"]

    if df.empty:
        return pd.DataFrame(columns=SALE_STANDARD_COLUMNS)

    dong_series = _pick_column(df, ["법정동", "umdNm", "동"], default_value="미상").astype(str).str.strip()
    name_series = _pick_column(
        df,
        ["아파트", "aptNm", "연립다세대", "mhouseNm", "단지", "offiNm", "건물명"],
        default_value="-",
    ).astype(str).str.strip()
    area_series = _pick_column(df, ["전용면적", "excluUseAr", "exclUseAr"], default_value=0.0).apply(_to_float)
    price_series = _pick_column(df, ["거래금액", "dealAmount"], default_value=0.0).apply(_to_float)
    day_series = _pick_column(df, ["일", "dealDay"], default_value=1).apply(lambda v: int(_to_float(v)) or 1)
    floor_series = _pick_column(df, ["층", "floor"], default_value="").astype(str).str.strip()
    build_year_series = _pick_column(df, ["건축년도", "buildYear"], default_value=0).apply(lambda v: int(_to_float(v)))

    normalized = pd.DataFrame(
        {
            "시도명": sido_name,
            "시군구명": sigungu_name,
            "시군구코드": str(sigungu_code).zfill(5),
            "법정동": dong_series.replace({"": "미상", "nan": "미상"}),
            "유형코드": type_code,
            "부동산유형": meta["label"],
            "단지명": name_series.replace({"": "-", "nan": "-"}),
            "전용면적": area_series.round(2),
            "거래금액": price_series.round(0).astype(int),
            "거래년월": str(ym),
            "거래일": day_series,
            "층": floor_series,
            "건축년도": build_year_series,
        }
    )
    return normalized[(normalized["전용면적"] > 0) & (normalized["거래금액"] > 0)].reset_index(drop=True)


def _check_sale_api_permissions(
    decoded_key: str,
    selected_types: List[str],
    test_ym: str,
) -> Tuple[List[str], List[str]]:
    """
    선택된 부동산 유형별 매매 실거래가 API의 활용신청(접근 권한) 여부를 사전에 점검합니다.
    권한이 없는 유형이 있더라도 프로그램 전체를 중단시키지 않고,
    조회 가능한 유형 목록과 미승인 유형 목록을 분리하여 반환합니다.
    """
    allowed_types: List[str] = []
    denied_labels: List[str] = []

    for type_code in selected_types:
        meta = PROPERTY_TYPES[type_code]
        params = {
            "serviceKey": decoded_key,
            "LAWD_CD": "11110",
            "DEAL_YMD": test_ym,
            "pageNo": 1,
            "numOfRows": 1,
        }
        try:
            resp = requests.get(meta["sale_endpoint"], params=params, timeout=12)
            if resp.status_code in (401, 403):
                denied_labels.append(meta["sale_api_name"])
                continue
            if resp.status_code == 429:
                raise ApiTrafficLimitError(f"[{meta['sale_api_name']}] 요청 한도 초과")
            _inspect_xml_error(resp.text, meta["sale_api_name"])
            allowed_types.append(type_code)
        except ApiAuthError:
            denied_labels.append(meta["sale_api_name"])
        except (ApiTrafficLimitError, ApiRequestError, requests.exceptions.RequestException):
            # 일시적 트래픽 초과 또는 네트워크 오류 시에도 월세 분석 기능을 보호하기 위해 예외 전파
            raise

    return allowed_types, denied_labels


def _fetch_single_sale_worker(
    decoded_key: str,
    type_code: str,
    sido_name: str,
    sigungu_name: str,
    sigungu_code: str,
    ym: str,
    cache_dir: Path,
    use_cache: bool,
    stop_event: threading.Event,
) -> Tuple[pd.DataFrame, bool]:
    """
    ThreadPoolExecutor 워커 스레드에서 실행되는 단일 (유형, 시군구, 연월) 매매 실거래가 조회 함수입니다.
    로컬 캐시(`./cache/sale_{유형}_{시군구코드}_{년월}.csv`)가 있으면 API 호출 없이 즉시 반환하며,
    로드 직후 해당 `sigungu_code`로 후처리 필터링을 강제 수행합니다.
    """
    norm_code = str(sigungu_code).strip()[:5].zfill(5)
    cache_path = get_sale_cache_path(cache_dir, type_code, norm_code, ym)

    if use_cache and cache_path.exists():
        try:
            cached = pd.read_csv(cache_path, dtype={"시군구코드": str, "거래년월": str, "층": str})
            if set(SALE_STANDARD_COLUMNS).issubset(cached.columns):
                cached_filtered = filter_df_by_sigungu_codes(
                    cached[SALE_STANDARD_COLUMNS], [norm_code]
                )
                return cached_filtered, True
        except Exception:
            pass

    if stop_event.is_set():
        return pd.DataFrame(columns=SALE_STANDARD_COLUMNS), False

    meta = PROPERTY_TYPES[type_code]
    raw_df = pd.DataFrame()
    pdr_succeeded = False

    # 1) PublicDataReader 우선 조회
    if TransactionPrice is not None:
        try:
            client = TransactionPrice(decoded_key)
            res = client.get_data(
                property_type=meta["pdr_type"],
                trade_type="매매",
                sigungu_code=norm_code,
                year_month=ym,
            )
            if isinstance(res, pd.DataFrame) and not res.empty:
                raw_df = res
                pdr_succeeded = True
        except Exception as exc:
            msg = str(exc).upper()
            if "LIMITED_NUMBER" in msg or "22" in msg:
                stop_event.set()
                raise ApiTrafficLimitError(f"[{meta['sale_api_name']}] 일일 트래픽 초과") from exc
            if "SERVICE_KEY" in msg or "ACCESS_DENIED" in msg:
                stop_event.set()
                raise ApiAuthError(f"[{meta['sale_api_name']}] 활용신청 미완료/인증 오류") from exc

    # 2) PublicDataReader가 빈 결과일 때 공식 엔드포인트 직접 조회로 교차 검증
    if not pdr_succeeded and not stop_event.is_set():
        try:
            raw_df = _fetch_sale_via_direct_requests(
                decoded_key=decoded_key,
                type_code=type_code,
                sigungu_code=norm_code,
                ym=ym,
            )
        except (ApiAuthError, ApiTrafficLimitError):
            stop_event.set()
            raise

    normalized = _normalize_raw_sale_dataframe(
        raw_df=raw_df,
        type_code=type_code,
        sido_name=sido_name,
        sigungu_name=sigungu_name,
        sigungu_code=norm_code,
        ym=ym,
    )
    normalized.to_csv(cache_path, index=False, encoding="utf-8-sig")
    return normalized, False


def fetch_top20_sale_data_parallel(
    api_key: str,
    top20_sigungu_df: pd.DataFrame,
    selected_types: List[str],
    sale_months: int = 3,
    cache_dir: Path = DEFAULT_CACHE_DIR,
    use_cache: bool = True,
    max_workers: int = MAX_WORKERS,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
    selected_codes: Optional[List[str]] = None,
) -> Tuple[pd.DataFrame, Dict[str, object]]:
    """
    [2단계 고속 수집] 월세 유망 지역으로 압축된 TOP 20 시·군·구에 대해서만
    최근 3개월 매매 실거래가(아파트/빌라/오피스텔)를 병렬 수집합니다.

    [우아한 실패 처리 (Graceful Fallback)]
    - 매매 실거래가 API 활용신청이 아직 되어 있지 않아 권한 오류가 발생하더라도
      예외로 앱을 중단시키지 않고, 친절한 안내 메시지(`warning`)와 함께 빈 DataFrame을 반환하여
      기존 월세 분석 및 수동 경매 계산기가 정상 작동하도록 보장합니다.
    """
    start_time = time.perf_counter()
    ym_list = get_recent_year_months(sale_months)
    empty_stats: Dict[str, object] = {
        "api_calls": 0,
        "cache_hits": 0,
        "total_rows": 0,
        "elapsed_sec": 0.0,
        "start_ym": ym_list[0],
        "end_ym": ym_list[-1],
        "warning": "",
    }

    if top20_sigungu_df is None or top20_sigungu_df.empty or not selected_types:
        return pd.DataFrame(columns=SALE_STANDARD_COLUMNS), empty_stats

    filtered_top20 = (
        filter_df_by_sigungu_codes(top20_sigungu_df, selected_codes)
        if selected_codes is not None
        else top20_sigungu_df.copy()
    )
    if filtered_top20.empty:
        return pd.DataFrame(columns=SALE_STANDARD_COLUMNS), empty_stats

    # 최대 20개 유망 시·군·구만 중복 제거하여 추출 (전체 권역 무차별 호출 방지)
    code_col = "시군구코드"
    sido_col = "시/도" if "시/도" in filtered_top20.columns else "시도명"
    sigungu_col = "시/군/구" if "시/군/구" in filtered_top20.columns else "시군구명"

    target_rows = (
        filtered_top20[[code_col, sido_col, sigungu_col]]
        .drop_duplicates(subset=[code_col])
        .head(20)
        .to_dict("records")
    )
    target_codes = normalize_sigungu_codes([rec[code_col] for rec in target_rows])

    decoded_key = normalize_service_key(api_key)

    # 캐시가 없는 신규 매매 API 호출이 필요한 유형만 선별
    uncached_types = set()
    for rec in target_rows:
        code = str(rec[code_col]).strip()[:5].zfill(5)
        for t in selected_types:
            for ym in ym_list:
                if not (use_cache and get_sale_cache_path(cache_dir, t, code, ym).exists()):
                    uncached_types.add(t)

    allowed_types = list(selected_types)
    warning_msg = ""

    # 신규 매매 API 호출이 필요한 경우 사전에 매매 API 활용신청 여부 점검
    if uncached_types:
        if progress_callback:
            progress_callback(0, 1, "🏠 [2단계] TOP 20 유망 지역 매매 실거래가 API 권한 확인 중...")
        try:
            checked_ok, denied_names = _check_sale_api_permissions(
                decoded_key=decoded_key,
                selected_types=list(uncached_types),
                test_ym=ym_list[-1],
            )
            # 캐시가 이미 있는 유형 + 권한이 확인된 유형만 진행
            allowed_types = [t for t in selected_types if (t not in uncached_types) or (t in checked_ok)]
            if denied_names:
                denied_str = ", ".join(denied_names)
                warning_msg = (
                    "공공데이터포털에서 매매 실거래가 API 활용신청이 필요합니다 "
                    "(월세 분석 및 수동 계산기는 정상 이용 가능)"
                    f"\n- 미승인/권한 없음 항목: {denied_str}"
                )
        except ApiTrafficLimitError:
            warning_msg = (
                "공공데이터포털 일일 트래픽 한도 초과로 매매 시세 조회를 건너뛰었습니다 "
                "(월세 분석 및 수동 계산기는 정상 이용 가능)"
            )
            allowed_types = [t for t in selected_types if t not in uncached_types]
        except Exception:
            warning_msg = (
                "매매 실거래가 API 연결이 일시적으로 지연되어 매매 시세 조회를 건너뛰었습니다 "
                "(월세 분석 및 수동 계산기는 정상 이용 가능)"
            )
            allowed_types = [t for t in selected_types if t not in uncached_types]

    if not allowed_types:
        empty_stats["warning"] = warning_msg or (
            "공공데이터포털에서 매매 실거래가 API 활용신청이 필요합니다 "
            "(월세 분석 및 수동 계산기는 정상 이용 가능)"
        )
        empty_stats["elapsed_sec"] = round(time.perf_counter() - start_time, 2)
        return pd.DataFrame(columns=SALE_STANDARD_COLUMNS), empty_stats

    # 작업 목록 생성 (최대 20개 시군구 x 허용 유형 x 최근 3개월)
    tasks = [
        (t, str(rec[sido_col]), str(rec[sigungu_col]), str(rec[code_col]).strip()[:5].zfill(5), ym)
        for rec in target_rows
        for t in allowed_types
        for ym in ym_list
    ]
    total_tasks = len(tasks)
    stop_event = threading.Event()
    frames: List[pd.DataFrame] = []
    cache_hits = 0
    api_calls = 0
    done_cnt = 0

    with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_map = {
            executor.submit(
                _fetch_single_sale_worker,
                decoded_key,
                t,
                sido,
                sigungu,
                code,
                ym,
                cache_dir,
                use_cache,
                stop_event,
            ): (t, sido, sigungu, ym)
            for (t, sido, sigungu, code, ym) in tasks
        }

        for future in concurrent.futures.as_completed(future_map):
            t, sido, sigungu, ym = future_map[future]
            try:
                part_df, from_cache = future.result()
                done_cnt += 1
                if from_cache:
                    cache_hits += 1
                else:
                    api_calls += 1
                if not part_df.empty:
                    frames.append(part_df)
            except ApiAuthError:
                stop_event.set()
                warning_msg = (
                    "공공데이터포털에서 매매 실거래가 API 활용신청이 필요합니다 "
                    "(월세 분석 및 수동 계산기는 정상 이용 가능)"
                )
            except ApiTrafficLimitError:
                stop_event.set()
                warning_msg = (
                    "공공데이터포털 일일 트래픽 초과로 일부 매매 시세 조회가 중단되었습니다 "
                    "(월세 분석 및 수동 계산기는 정상 이용 가능)"
                )
            except Exception:
                done_cnt += 1
                continue

            if progress_callback:
                t_label = PROPERTY_TYPES[t]["short_label"]
                progress_callback(
                    done_cnt,
                    max(total_tasks, 1),
                    f"🏠 [2단계 매매 시세 병렬 조회] {sido} {sigungu} · {t_label} · {ym[:4]}.{ym[4:]} ({done_cnt}/{total_tasks})",
                )

    elapsed = round(time.perf_counter() - start_time, 2)
    combined = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=SALE_STANDARD_COLUMNS)
    # 최종 매매 DataFrame에도 선택 권역 시·군·구 코드 기준 후처리 필터링 강제 적용
    filter_codes = normalize_sigungu_codes(selected_codes) if selected_codes is not None else target_codes
    combined = filter_df_by_sigungu_codes(combined, filter_codes)
    stats = {
        "api_calls": api_calls,
        "cache_hits": cache_hits,
        "total_rows": len(combined),
        "elapsed_sec": elapsed,
        "start_ym": ym_list[0],
        "end_ym": ym_list[-1],
        "warning": warning_msg,
    }
    return combined, stats


def load_cached_sale_data(
    top20_sigungu_df: pd.DataFrame,
    selected_types: List[str],
    sale_months: int = 3,
    selected_codes: Optional[List[str]] = None,
    cache_dir: Path = DEFAULT_CACHE_DIR,
) -> Tuple[pd.DataFrame, Dict[str, object]]:
    """
    외부 API를 호출하지 않고 로컬 `./cache/sale_{유형}_{시군구코드}_{년월}.csv`에
    이미 저장된 매매 캐시만 읽어 반환하며 `selected_codes` 후처리 필터링을 강제 적용합니다.
    """
    start_time = time.perf_counter()
    ym_list = get_recent_year_months(sale_months)
    empty_stats: Dict[str, object] = {
        "api_calls": 0,
        "cache_hits": 0,
        "total_rows": 0,
        "elapsed_sec": 0.0,
        "start_ym": ym_list[0],
        "end_ym": ym_list[-1],
        "warning": "",
    }
    if top20_sigungu_df is None or top20_sigungu_df.empty or not selected_types:
        return pd.DataFrame(columns=SALE_STANDARD_COLUMNS), empty_stats

    filtered_top20 = (
        filter_df_by_sigungu_codes(top20_sigungu_df, selected_codes)
        if selected_codes is not None
        else top20_sigungu_df.copy()
    )
    if filtered_top20.empty:
        return pd.DataFrame(columns=SALE_STANDARD_COLUMNS), empty_stats

    target_codes = extract_selected_codes(filtered_top20)[:20]
    frames: List[pd.DataFrame] = []
    cache_hits = 0

    for code in target_codes:
        for t in selected_types:
            for ym in ym_list:
                c_path = get_sale_cache_path(cache_dir, t, code, ym)
                if not c_path.exists():
                    continue
                try:
                    cached = pd.read_csv(c_path, dtype={"시군구코드": str, "거래년월": str, "층": str})
                    if set(SALE_STANDARD_COLUMNS).issubset(cached.columns):
                        cached_filtered = filter_df_by_sigungu_codes(
                            cached[SALE_STANDARD_COLUMNS], [code]
                        )
                        if not cached_filtered.empty:
                            frames.append(cached_filtered)
                        cache_hits += 1
                except Exception:
                    continue

    combined = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=SALE_STANDARD_COLUMNS)
    filter_codes = normalize_sigungu_codes(selected_codes) if selected_codes is not None else target_codes
    combined = filter_df_by_sigungu_codes(combined, filter_codes)
    elapsed = round(time.perf_counter() - start_time, 2)
    return combined, {
        "api_calls": 0,
        "cache_hits": cache_hits,
        "total_rows": len(combined),
        "elapsed_sec": elapsed,
        "start_ym": ym_list[0],
        "end_ym": ym_list[-1],
        "warning": "",
    }


def generate_sample_sale_data(
    top20_sigungu_df: pd.DataFrame,
    sale_months: int = 3,
    selected_codes: Optional[List[str]] = None,
) -> Tuple[pd.DataFrame, Dict[str, object]]:
    """
    '샘플 데이터로 미리보기' 모드에서도 TOP 20 유망 지역의 평균 매매 시세,
    추천 목표 낙찰가(75%), 시세 대비 월세 수익률 및 탭 2 안전마진이 정상 작동하도록
    현실적인 소형 매매 실거래가 샘플 데이터를 생성합니다.

    (지역별 월세 수준에 연동해 자연스러운 매매가 분포를 만들며,
     소수의 직거래/특수거래 이상치도 포함해 하위 5%·상위 5% 절사평균 로직을 검증합니다.)
    """
    ym_list = get_recent_year_months(sale_months)
    if top20_sigungu_df is None or top20_sigungu_df.empty:
        return pd.DataFrame(columns=SALE_STANDARD_COLUMNS), {
            "api_calls": 0,
            "cache_hits": 0,
            "total_rows": 0,
            "elapsed_sec": 0.05,
            "start_ym": ym_list[0],
            "end_ym": ym_list[-1],
            "warning": "",
        }

    filtered_top20 = (
        filter_df_by_sigungu_codes(top20_sigungu_df, selected_codes)
        if selected_codes is not None
        else top20_sigungu_df.copy()
    )
    if filtered_top20.empty:
        return pd.DataFrame(columns=SALE_STANDARD_COLUMNS), {
            "api_calls": 0,
            "cache_hits": 0,
            "total_rows": 0,
            "elapsed_sec": 0.05,
            "start_ym": ym_list[0],
            "end_ym": ym_list[-1],
            "warning": "",
        }

    rng = np.random.default_rng(777)
    profile_map = {p[0]: p for p in _SAMPLE_REGION_PROFILES}

    code_col = "시군구코드"
    sido_col = "시/도" if "시/도" in filtered_top20.columns else "시도명"
    sigungu_col = "시/군/구" if "시/군/구" in filtered_top20.columns else "시군구명"

    rows: List[Dict[str, object]] = []
    for _, rec in filtered_top20.drop_duplicates(subset=[code_col]).head(20).iterrows():
        code = str(rec[code_col]).strip()[:5].zfill(5)
        sido = str(rec[sido_col])
        sigungu = str(rec[sigungu_col])
        prof = profile_map.get(code)
        dongs = prof[3] if prof else ["중앙동"]
        base_rent = prof[6] if prof else 55

        # 시·도별 수익률 특성 반영 (서울은 매매가 높음 -> 시세대비 수익률 4~5%, 지방/인천은 6~8%)
        if "서울" in sido:
            price_mult = 310.0
        elif "경기" in sido:
            price_mult = 265.0
        elif any(m in sido for m in ("인천", "부산", "대전", "대구", "울산", "광주")):
            price_mult = 225.0
        else:
            price_mult = 205.0

        base_sale_price = base_rent * price_mult  # 단위: 만원 (예: 65만 * 310 ≈ 2억 150만 원)

        for ym in ym_list:
            for type_code in ("A01", "C03", "D02"):
                meta = PROPERTY_TYPES[type_code]
                n_tx = int(rng.integers(8, 18))

                if type_code == "A01":
                    areas = np.clip(rng.normal(51.0, 10.0, size=n_tx), 28.0, 84.0)
                    type_mult = 1.25
                elif type_code == "C03":
                    areas = np.clip(rng.normal(38.0, 8.5, size=n_tx), 18.0, 62.0)
                    type_mult = 0.92
                else:
                    areas = np.clip(rng.normal(27.0, 7.0, size=n_tx), 15.0, 56.0)
                    type_mult = 0.85

                dong_choices = rng.choice(dongs, size=n_tx)
                bldg_choices = rng.choice(_BUILDING_PREFIXES[type_code], size=n_tx)

                for i in range(n_tx):
                    area = round(float(areas[i]), 2)
                    area_factor = 0.70 + (area / 50.0) * 0.48
                    price = base_sale_price * type_mult * area_factor * rng.normal(1.0, 0.11)

                    # 약 6% 확률로 직거래/특수거래 이상치(매우 낮거나 높음) 삽입 -> 5% 절사평균 검증
                    outlier_roll = rng.random()
                    if outlier_roll < 0.03:
                        price *= 0.45
                    elif outlier_roll < 0.06:
                        price *= 1.85

                    price_int = int(max(4500, round(price / 100.0) * 100))
                    rows.append(
                        {
                            "시도명": sido,
                            "시군구명": sigungu,
                            "시군구코드": code,
                            "법정동": str(dong_choices[i]),
                            "유형코드": type_code,
                            "부동산유형": meta["label"],
                            "단지명": f"{dong_choices[i]} {bldg_choices[i]}",
                            "전용면적": area,
                            "거래금액": price_int,
                            "거래년월": ym,
                            "거래일": int(rng.integers(1, 29)),
                            "층": str(int(rng.integers(1, 15))),
                            "건축년도": int(rng.integers(1998, 2024)),
                        }
                    )

    sale_df = pd.DataFrame(rows, columns=SALE_STANDARD_COLUMNS)
    if selected_codes is not None:
        sale_df = filter_df_by_sigungu_codes(sale_df, selected_codes)
    stats = {
        "api_calls": 0,
        "cache_hits": 0,
        "total_rows": len(sale_df),
        "elapsed_sec": 0.05,
        "start_ym": ym_list[0],
        "end_ym": ym_list[-1],
        "warning": "",
    }
    return sale_df, stats


