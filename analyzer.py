"""
analyzer.py
====================================================================
소액 부동산 경매 투자 맞춤 필터링, 시·군·구 및 읍·면·동 단위 스코어링,
네이버 부동산 바로가기 링크 생성 및 멀티시트 엑셀(.xlsx) 내보내기 모듈

주요 기능:
1. 전세(월세=0) 제외 및 소액 경매 조건(전용면적 상한선, 보증금 상한선, 부동산 유형) 필터링
2. 시·군·구 단위 및 읍·면·동(법정동) 단위 핵심 지표 집계:
   - 월세 총 거래건수 (거래 회전율 = 공실 방어력)
   - 전체 전월세 거래 중 월세 비중 (%)
   - 평균 보증금 및 평균 월세액 (만원)
   - 최근 1개월 대비 거래량 증감률 (%)
   - 주력 부동산 유형 및 유형별 월세 거래건수
3. '월세 활성도 종합 점수(0~100점)' 산출 및 유망 지역 TOP 20 랭킹 생성
4. 네이버 부동산 월세(tradeTypes=B2 & 선택한 realEstateTypes) 바로가기 링크 생성
   (웹 크롤링 금지 원칙 준수 — 순수 브라우저 이동용 URL만 조합)
5. openpyxl 서식 적용 멀티시트 엑셀(.xlsx) 파일 생성
"""

from __future__ import annotations

from io import BytesIO
from typing import Dict, List, Optional, Tuple
import urllib.parse

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from data_fetcher import PROPERTY_TYPES, filter_df_by_sigungu_codes


# ====================================================================
# 1. 월세 활성도 종합 점수 가중치 (합계 = 1.00)
# ====================================================================

SCORE_WEIGHTS: Dict[str, float] = {
    "volume": 0.40,  # 월세 거래건수 (거래 회전율 = 공실 방어력)
    "ratio": 0.25,   # 전체 전월세 거래 중 월세 비중 (%)
    "rent": 0.20,    # 평균 월세액 (만원, 현금흐름 수익성)
    "growth": 0.15,  # 최근 1개월 대비 월세 거래량 증감률 (%)
}


# ====================================================================
# 2. 네이버 부동산 바로가기 링크 생성 (크롤링 금지 원칙 준수)
# ====================================================================

_NAVER_SEARCH_TYPE_MAP: Dict[str, str] = {
    "A01": "소형아파트",
    "소형 아파트": "소형아파트",
    "아파트": "소형아파트",
    "C03": "빌라",
    "빌라(연립/다세대)": "빌라",
    "빌라": "빌라",
    "D02": "오피스텔",
    "오피스텔": "오피스텔",
}


def _extract_primary_dong(dong_text: object) -> str:
    """
    '개금동, 가야동'처럼 쉼표(,)로 구분된 복수 읍·면·동 텍스트에서
    가장 거래가 많은 첫 번째 동 이름 1개만 정제해 추출합니다.
    """
    if dong_text is None or (isinstance(dong_text, float) and np.isnan(dong_text)):
        return ""
    primary = str(dong_text).split(",")[0].strip()
    if primary in ("", "-", "미상", "nan", "None"):
        return ""
    return primary


def _resolve_naver_property_keyword(
    property_type: Optional[str],
    selected_types: Optional[List[str]] = None,
) -> str:
    """행의 주력 유형(또는 선택 유형)을 네이버 검색에 최적화된 매물 유형 키워드로 정규화합니다."""
    raw = str(property_type or "").strip()
    if raw in _NAVER_SEARCH_TYPE_MAP:
        return _NAVER_SEARCH_TYPE_MAP[raw]
    if "오피스텔" in raw:
        return "오피스텔"
    if "빌라" in raw or "연립" in raw or "다세대" in raw:
        return "빌라"
    if "아파트" in raw:
        return "소형아파트"

    if selected_types:
        for code in ("D02", "C03", "A01"):
            if code in selected_types:
                return _NAVER_SEARCH_TYPE_MAP[code]
    return "오피스텔"


def build_naver_land_url(
    sido: str = "",
    sigungu: str = "",
    dong: str = "",
    property_type: Optional[str] = None,
    selected_types: Optional[List[str]] = None,
) -> str:
    """
    해당 행의 정확한 행정구역(`시/도` + `시/군/구` + 정제된 첫 번째 `읍/면/동`)과
    매물 유형(`오피스텔` / `빌라` / `소형아파트`) + `월세` 조합으로
    네이버 부동산 검색 결과 바로가기 URL을 생성합니다.

    - 복수 동(`"개금동, 가야동"`)은 `.split(",")[0].strip()`으로 첫 번째 핵심 동 1개만 사용합니다.
    - 전국 중복 구 이름(`서구`, `남구`, `중구` 등) 오탐을 막기 위해 반드시 `시/도`를 맨 앞에 포함합니다.
    """
    clean_sido = str(sido or "").strip()
    clean_sigungu = str(sigungu or "").strip()
    primary_dong = _extract_primary_dong(dong)
    prop_keyword = _resolve_naver_property_keyword(property_type, selected_types)

    query_parts = [
        part
        for part in (clean_sido, clean_sigungu, primary_dong, prop_keyword, "월세")
        if part and part not in ("-", "미상", "nan", "None")
    ]
    search_query = " ".join(query_parts)
    encoded_query = urllib.parse.quote(search_query)
    return f"https://search.naver.com/search.naver?query={encoded_query}"


def _attach_naver_land_urls(df: pd.DataFrame, selected_types: List[str]) -> pd.DataFrame:
    """
    시·군·구 단위 TOP 20 및 읍·면·동 단위 TOP 20 결과 DataFrame 모두에
    동일한 링크 생성 함수(`build_naver_land_url`)를 적용해 `네이버 부동산` 컬럼을 생성합니다.
    """
    if df.empty:
        return df
    result = df.copy()
    result["네이버 부동산"] = result.apply(
        lambda row: build_naver_land_url(
            sido=row.get("시/도", ""),
            sigungu=row.get("시/군/구", ""),
            dong=row.get("읍/면/동", ""),
            property_type=row.get("주력 유형", ""),
            selected_types=selected_types,
        ),
        axis=1,
    )
    return result


# ====================================================================
# 3. 소액 경매 맞춤 필터링
# ====================================================================

def filter_rent_data(
    raw_df: pd.DataFrame,
    selected_types: List[str],
    min_area: float = 10.0,
    max_area: float = 60.0,
    max_deposit: int = 3000,
    selected_codes: Optional[List[str]] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    수집된 전체 전월세 실거래가 데이터에서 소액 경매 기준에 맞는 월세 거래만 필터링합니다.
    `selected_codes`가 전달되면 해당 시·군·구 코드(5자리)에 속한 행만 남도록
    `.isin(selected_codes)` 후처리 필터링을 반드시 먼저 적용합니다.

    Returns:
        (df_area_all, df_monthly):
        - df_area_all: 선택 권역 + 선택 유형 + 전용면적 조건을 충족하는 전체 전월세(전세+월세) 거래
                       ('전체 전월세 거래 중 월세 비중(%)' 계산용 분모)
        - df_monthly: 전세 제외(월세 > 0) + 보증금 상한선 이하 소액 경매 타겟 월세 거래
    """
    if raw_df is None or raw_df.empty:
        empty = pd.DataFrame()
        return empty, empty

    df = raw_df.copy()
    df["전용면적"] = pd.to_numeric(df["전용면적"], errors="coerce").fillna(0.0)
    df["보증금"] = pd.to_numeric(df["보증금"], errors="coerce").fillna(0.0)
    df["월세"] = pd.to_numeric(df["월세"], errors="coerce").fillna(0.0)
    df["시군구코드"] = df["시군구코드"].astype(str).str.strip().str[:5].str.zfill(5)
    df["거래년월"] = df["거래년월"].astype(str).str.strip()
    df["법정동"] = df["법정동"].fillna("미상").astype(str).str.strip()

    # 0차 필터(강제): 현재 선택된 권역의 시·군·구 코드(`selected_codes`)만 남기기
    if selected_codes is not None:
        df = filter_df_by_sigungu_codes(df, selected_codes)
        if df.empty:
            empty = pd.DataFrame(columns=raw_df.columns)
            return empty, empty

    # 1차 필터: 선택된 부동산 유형 + 전용면적 범위 (전세+월세)
    type_mask = df["유형코드"].isin(selected_types)
    area_mask = (df["전용면적"] >= float(min_area)) & (df["전용면적"] <= float(max_area))
    df_area_all = df[type_mask & area_mask].copy().reset_index(drop=True)

    # 2차 필터: 전세 제외(월세 > 0) + 보증금 상한선 이하
    monthly_mask = (df_area_all["월세"] > 0) & (df_area_all["보증금"] <= float(max_deposit))
    df_monthly = df_area_all[monthly_mask].copy().reset_index(drop=True)

    return df_area_all, df_monthly


# ====================================================================
# 4. 정규화 · 증감률 · 공통 집계 엔진
# ====================================================================

def _min_max_normalize(series: pd.Series) -> pd.Series:
    """지표 시리즈를 0~100점 스케일로 Min-Max 정규화합니다 (단일값일 경우 50.0점 부여)."""
    if series.empty:
        return series
    min_val, max_val = float(series.min()), float(series.max())
    if np.isclose(max_val, min_val):
        return pd.Series([50.0] * len(series), index=series.index)
    return ((series - min_val) / (max_val - min_val)) * 100.0


def _compute_growth_rate(latest_cnt: int, prev_cnt: int, has_prev_month: bool) -> float:
    """최근 1개월 거래량 대비 직전 1개월 거래량의 증감률(%)을 안전하게 계산합니다."""
    if not has_prev_month:
        return 0.0
    if prev_cnt == 0:
        return 100.0 if latest_cnt > 0 else 0.0
    return round(((latest_cnt - prev_cnt) / prev_cnt) * 100.0, 1)


def _aggregate_by_group(
    df_area_all: pd.DataFrame,
    df_monthly: pd.DataFrame,
    group_cols: List[str],
    selected_types: List[str],
) -> pd.DataFrame:
    """시·군·구 단위 또는 읍·면·동 단위로 월세 활성도 지표와 종합 점수를 계산합니다."""
    if df_monthly.empty:
        return pd.DataFrame()

    all_yms = sorted(df_area_all["거래년월"].dropna().unique().tolist())
    latest_ym = all_yms[-1] if len(all_yms) >= 1 else None
    prev_ym = all_yms[-2] if len(all_yms) >= 2 else None
    has_prev = prev_ym is not None

    # 1) 전체 전월세 거래건수 및 전체 월세 건수(월세 > 0) 집계 -> 월세 비중(%) 산출
    all_grp = (
        df_area_all.groupby(group_cols, as_index=False)
        .agg(
            전체_전월세건수=("월세", "size"),
            전체_월세건수=("월세", lambda s: int((s > 0).sum())),
        )
    )

    # 2) 소액 경매 조건 통과 월세 거래 집계
    monthly_grp = (
        df_monthly.groupby(group_cols, as_index=False)
        .agg(
            월세_거래건수=("월세", "size"),
            평균_보증금=("보증금", "mean"),
            평균_월세=("월세", "mean"),
            평균_전용면적=("전용면적", "mean"),
        )
    )

    # 3) 유형별(A01/C03/D02) 월세 거래건수 피벗 -> 주력 유형 판별
    type_pivot = (
        df_monthly.pivot_table(
            index=group_cols,
            columns="유형코드",
            values="월세",
            aggfunc="size",
            fill_value=0,
        )
        .reset_index()
    )
    for code in ("A01", "C03", "D02"):
        if code not in type_pivot.columns:
            type_pivot[code] = 0

    def _find_dominant_type(row) -> str:
        counts = {"A01": int(row["A01"]), "C03": int(row["C03"]), "D02": int(row["D02"])}
        best_code = max(counts, key=counts.get)
        return PROPERTY_TYPES[best_code]["label"]

    type_pivot["주력 유형"] = type_pivot.apply(_find_dominant_type, axis=1)
    type_pivot = type_pivot.rename(
        columns={"A01": "아파트_건수", "C03": "빌라_건수", "D02": "오피스텔_건수"}
    )

    # 4) 최근 1개월 vs 직전 1개월 월세 거래건수 -> 증감률(%) 산출
    latest_df = (
        df_monthly[df_monthly["거래년월"] == latest_ym]
        .groupby(group_cols, as_index=False)
        .size()
        .rename(columns={"size": "최근월_건수"})
        if latest_ym
        else pd.DataFrame(columns=group_cols + ["최근월_건수"])
    )
    prev_df = (
        df_monthly[df_monthly["거래년월"] == prev_ym]
        .groupby(group_cols, as_index=False)
        .size()
        .rename(columns={"size": "직전월_건수"})
        if prev_ym
        else pd.DataFrame(columns=group_cols + ["직전월_건수"])
    )

    # 5) 집계 결과 병합
    merged = (
        monthly_grp
        .merge(all_grp, on=group_cols, how="left")
        .merge(type_pivot, on=group_cols, how="left")
        .merge(latest_df, on=group_cols, how="left")
        .merge(prev_df, on=group_cols, how="left")
    )

    merged["최근월_건수"] = merged["최근월_건수"].fillna(0).astype(int)
    merged["직전월_건수"] = merged["직전월_건수"].fillna(0).astype(int)
    merged["전체_전월세건수"] = merged["전체_전월세건수"].fillna(merged["월세_거래건수"]).astype(int)
    merged["전체_월세건수"] = merged["전체_월세건수"].fillna(merged["월세_거래건수"]).astype(int)

    merged["월세 비중(%)"] = np.where(
        merged["전체_전월세건수"] > 0,
        (merged["전체_월세건수"] / merged["전체_전월세건수"]) * 100.0,
        0.0,
    ).round(1)

    merged["최근 1개월 증감률(%)"] = merged.apply(
        lambda r: _compute_growth_rate(int(r["최근월_건수"]), int(r["직전월_건수"]), has_prev),
        axis=1,
    )

    merged["평균 보증금(만원)"] = merged["평균_보증금"].round(0).astype(int)
    merged["평균 월세(만원)"] = merged["평균_월세"].round(1)
    merged["평균 전용면적(㎡)"] = merged["평균_전용면적"].round(1)
    merged["연간 월세 환산(만원)"] = (merged["평균_월세"] * 12).round(0).astype(int)

    # 6) '월세 활성도 종합 점수' 산출 (0 ~ 100점)
    score_volume = _min_max_normalize(np.log1p(merged["월세_거래건수"].astype(float)))
    score_ratio = _min_max_normalize(merged["월세 비중(%)"].astype(float))
    score_rent = _min_max_normalize(merged["평균 월세(만원)"].astype(float))
    score_growth = _min_max_normalize(merged["최근 1개월 증감률(%)"].clip(-50.0, 100.0))

    merged["월세 활성도 점수"] = (
        score_volume * SCORE_WEIGHTS["volume"]
        + score_ratio * SCORE_WEIGHTS["ratio"]
        + score_rent * SCORE_WEIGHTS["rent"]
        + score_growth * SCORE_WEIGHTS["growth"]
    ).round(1)

    # 점수 내림차순 정렬 및 순위 부여
    merged = merged.sort_values(
        by=["월세 활성도 점수", "월세_거래건수", "평균 월세(만원)"],
        ascending=[False, False, False],
    ).reset_index(drop=True)
    merged.insert(0, "순위", range(1, len(merged) + 1))

    merged = merged.rename(
        columns={
            "시도명": "시/도",
            "시군구명": "시/군/구",
            "법정동": "읍/면/동",
            "월세_거래건수": "월세 거래건수",
        }
    )

    drop_cols = ["평균_보증금", "평균_월세", "평균_전용면적"]
    return merged.drop(columns=[c for c in drop_cols if c in merged.columns])


# ====================================================================
# 5. 시·군·구 단위 및 읍·면·동 단위 TOP 20 분석 함수
# ====================================================================

def _extract_top_dongs_per_sigungu(df_monthly: pd.DataFrame, max_names: int = 2) -> Dict[str, str]:
    """
    각 시·군·구별로 월세 거래가 가장 활발한 대표 읍·면·동 상위 N개를 문자열로 요약합니다.
    (예: '신림동, 봉천동')
    """
    if df_monthly.empty:
        return {}

    dong_counts = (
        df_monthly.groupby(["시군구코드", "법정동"], as_index=False)
        .size()
        .sort_values(["시군구코드", "size"], ascending=[True, False])
    )
    result: Dict[str, str] = {}
    for code, grp in dong_counts.groupby("시군구코드"):
        top_names = grp["법정동"].head(max_names).tolist()
        result[str(code).zfill(5)] = ", ".join(top_names)
    return result


def analyze_regions(
    df_area_all: pd.DataFrame,
    df_monthly: pd.DataFrame,
    selected_types: List[str],
    top_n: int = 20,
    selected_codes: Optional[List[str]] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    시·군·구 단위로 월세 활성도 종합 점수 및 유망 지역 TOP 20을 산출합니다.
    각 시·군·구의 핵심 거래 읍·면·동 정보(`읍/면/동` 컬럼)도 함께 포함합니다.
    """
    area_sub = (
        filter_df_by_sigungu_codes(df_area_all, selected_codes)
        if selected_codes is not None
        else df_area_all
    )
    monthly_sub = (
        filter_df_by_sigungu_codes(df_monthly, selected_codes)
        if selected_codes is not None
        else df_monthly
    )
    if monthly_sub.empty:
        return pd.DataFrame(), pd.DataFrame()

    all_ranked = _aggregate_by_group(
        df_area_all=area_sub,
        df_monthly=monthly_sub,
        group_cols=["시도명", "시군구명", "시군구코드"],
        selected_types=selected_types,
    )
    if all_ranked.empty:
        return pd.DataFrame(), pd.DataFrame()

    # 해당 시·군·구 내 최다 월세 거래 대표 읍·면·동 매핑 (표시 텍스트는 '개금동, 가야동' 유지)
    top_dong_map = _extract_top_dongs_per_sigungu(monthly_sub, max_names=2)
    all_ranked["읍/면/동"] = all_ranked["시군구코드"].map(top_dong_map).fillna("-")

    # 시/도 + 시/군/구 + 첫 번째 핵심 동 + 주력 매물유형 기준 네이버 부동산 검색 링크 생성
    all_ranked = _attach_naver_land_urls(all_ranked, selected_types)

    # 차트 라벨용 간결한 지역명 (예: '서울 관악구')
    all_ranked["지역명"] = (
        all_ranked["시/도"].str.replace("특별시|광역시|특별자치시|특별자치도", "", regex=True).str.strip()
        + " "
        + all_ranked["시/군/구"]
    )

    top_df = all_ranked.head(top_n).copy().reset_index(drop=True)
    return top_df, all_ranked


def analyze_beopjeongdong(
    df_area_all: pd.DataFrame,
    df_monthly: pd.DataFrame,
    selected_types: List[str],
    sigungu_code: Optional[str] = None,
    min_tx_count: int = 3,
    top_n: int = 20,
    selected_codes: Optional[List[str]] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    읍·면·동(법정동) 단위로 월세 활성도 종합 점수 및 순위를 집계합니다.

    Returns:
        (top_dong_df, all_dong_df): 상위 N개(기본 TOP 20) 및 전체 읍·면·동 순위 DataFrame
    """
    if df_monthly.empty:
        return pd.DataFrame(), pd.DataFrame()

    area_sub = (
        filter_df_by_sigungu_codes(df_area_all, selected_codes)
        if selected_codes is not None
        else df_area_all
    )
    monthly_sub = (
        filter_df_by_sigungu_codes(df_monthly, selected_codes)
        if selected_codes is not None
        else df_monthly
    )
    if monthly_sub.empty:
        return pd.DataFrame(), pd.DataFrame()

    if sigungu_code:
        code_norm = str(sigungu_code).strip()[:5].zfill(5)
        area_sub = area_sub[area_sub["시군구코드"] == code_norm]
        monthly_sub = monthly_sub[monthly_sub["시군구코드"] == code_norm]

    dong_ranked = _aggregate_by_group(
        df_area_all=area_sub,
        df_monthly=monthly_sub,
        group_cols=["시도명", "시군구명", "시군구코드", "법정동"],
        selected_types=selected_types,
    )
    if dong_ranked.empty:
        return pd.DataFrame(), pd.DataFrame()

    # 표본이 극소수인 읍·면·동 노이즈 완화 (단, 전체가 미만이면 그대로 유지)
    filtered = dong_ranked[dong_ranked["월세 거래건수"] >= min_tx_count].copy()
    if not filtered.empty:
        filtered["순위"] = range(1, len(filtered) + 1)
        dong_ranked = filtered.reset_index(drop=True)

    # 시·군·구 단위와 동일한 링크 생성 함수로 네이버 부동산 검색 링크 생성
    dong_ranked = _attach_naver_land_urls(dong_ranked, selected_types)

    dong_ranked["지역명"] = dong_ranked["시/군/구"] + " " + dong_ranked["읍/면/동"]
    top_dong_df = dong_ranked.head(top_n).copy().reset_index(drop=True)
    return top_dong_df, dong_ranked


def compute_summary_metrics(
    df_area_all: pd.DataFrame,
    df_monthly: pd.DataFrame,
    ranked_df: pd.DataFrame,
    is_dong_level: bool = False,
) -> Dict[str, object]:
    """대시보드 상단 요약 카드(`st.metric`)에 표시할 권역 핵심 KPI를 계산합니다."""
    if df_monthly.empty or ranked_df.empty:
        return {
            "top1_region": "-",
            "top1_score": 0.0,
            "top1_tx_count": 0,
            "avg_monthly_rent": 0.0,
            "avg_deposit": 0,
            "total_monthly_tx": 0,
            "overall_rent_ratio": 0.0,
            "analyzed_units": 0,
        }

    top1 = ranked_df.iloc[0]
    if is_dong_level and "읍/면/동" in ranked_df.columns:
        top1_name = f"{top1['시/군/구']} {top1['읍/면/동']}"
    else:
        top1_name = f"{top1['시/도']} {top1['시/군/구']}"

    total_all = len(df_area_all)
    total_rent_all = int((df_area_all["월세"] > 0).sum()) if total_all > 0 else 0
    overall_ratio = round((total_rent_all / total_all) * 100.0, 1) if total_all > 0 else 0.0

    return {
        "top1_region": top1_name,
        "top1_score": float(top1["월세 활성도 점수"]),
        "top1_tx_count": int(top1["월세 거래건수"]),
        "avg_monthly_rent": round(float(df_monthly["월세"].mean()), 1),
        "avg_deposit": int(round(float(df_monthly["보증금"].mean()))),
        "total_monthly_tx": int(len(df_monthly)),
        "overall_rent_ratio": overall_ratio,
        "analyzed_units": int(len(ranked_df)),
    }


# ====================================================================
# 5-2. 소형 평수 평균 매매 시세(이상치 제외) · 추천 목표 낙찰가 · 시세 대비 수익률
# ====================================================================

def _trimmed_mean_5pct(values: pd.Series) -> float:
    """
    직거래·가족간 특수거래 등 극단적 이상치(하위 5% 미만, 상위 5% 초과)를 제외하고
    지역의 현실적인 평균 매매 시세(절사평균, Trimmed Mean)를 계산합니다.
    표본이 4건 미만인 경우에는 그대로 단순 평균을 반환합니다.
    """
    clean = pd.to_numeric(values, errors="coerce").dropna()
    clean = clean[clean > 0]
    if clean.empty:
        return np.nan
    if len(clean) < 4:
        return float(clean.mean())

    low_cut = float(clean.quantile(0.05))
    high_cut = float(clean.quantile(0.95))
    trimmed = clean[(clean >= low_cut) & (clean <= high_cut)]
    if trimmed.empty:
        return float(clean.mean())
    return float(trimmed.mean())


def summarize_sale_prices(
    sale_df: Optional[pd.DataFrame],
    selected_types: List[str],
    min_area: float = 10.0,
    max_area: float = 60.0,
    selected_codes: Optional[List[str]] = None,
) -> pd.DataFrame:
    """
    TOP 20 대상 매매 실거래가 DataFrame에서 사이드바와 동일한 전용면적·유형·권역(`selected_codes`) 조건으로 필터링하고,
    시·군·구별 하위 5%·상위 5% 이상치를 제외한 평균 매매 시세(만원)를 집계합니다.

    Returns:
        DataFrame: ['시군구코드', '매매_거래건수', '평균 매매 시세(만원)']
    """
    empty_cols = ["시군구코드", "매매_거래건수", "평균 매매 시세(만원)"]
    if sale_df is None or sale_df.empty:
        return pd.DataFrame(columns=empty_cols)

    df = sale_df.copy()
    df["전용면적"] = pd.to_numeric(df["전용면적"], errors="coerce").fillna(0.0)
    df["거래금액"] = pd.to_numeric(df["거래금액"], errors="coerce").fillna(0.0)
    df["시군구코드"] = df["시군구코드"].astype(str).str.strip().str[:5].str.zfill(5)

    if selected_codes is not None:
        df = filter_df_by_sigungu_codes(df, selected_codes)
        if df.empty:
            return pd.DataFrame(columns=empty_cols)

    mask = (
        df["유형코드"].isin(selected_types)
        & (df["전용면적"] >= float(min_area))
        & (df["전용면적"] <= float(max_area))
        & (df["거래금액"] > 0)
    )
    filtered = df[mask].copy()
    if filtered.empty:
        return pd.DataFrame(columns=empty_cols)

    grouped = (
        filtered.groupby("시군구코드", as_index=False)
        .agg(
            매매_거래건수=("거래금액", "size"),
            평균_매매가=("거래금액", _trimmed_mean_5pct),
        )
    )
    grouped["평균 매매 시세(만원)"] = grouped["평균_매매가"].round(0)
    return grouped[["시군구코드", "매매_거래건수", "평균 매매 시세(만원)"]]


def enrich_with_sale_prices(
    ranked_df: pd.DataFrame,
    sale_summary_df: Optional[pd.DataFrame],
    target_bid_ratio: float = 75.0,
) -> pd.DataFrame:
    """
    월세 유망 지역 TOP 20 테이블에 매매 시세 지표를 결합합니다.

    추가되는 3개 컬럼:
    1) 평균 매매 시세(만원)                       : 소형 평수 이상치(상·하위 5%) 제외 절사평균
    2) 추천 목표 낙찰가(시세 75% 기준, 만원)       : 평균 매매 시세 × (target_bid_ratio / 100)
    3) 시세 대비 월세 수익률(%)                   : (평균 월세 × 12) / (평균 매매 시세 - 평균 보증금) × 100

    [예외 처리]
    - 특정 시·군·구의 최근 3개월 소형 매매 거래가 0건인 경우 에러 없이 NaN으로 안전하게 유지합니다.
    - (평균 매매 시세 - 평균 보증금) <= 0 인 극단적 케이스도 ZeroDivisionError 없이 NaN 처리합니다.
    """
    if ranked_df is None or ranked_df.empty:
        return pd.DataFrame()

    df = ranked_df.copy()
    df["시군구코드"] = df["시군구코드"].astype(str).str.strip().str[:5].str.zfill(5)

    # 기존 매매 컬럼이 이미 있다면 재계산을 위해 제거
    sale_cols = [
        "매매_거래건수",
        "평균 매매 시세(만원)",
        "추천 목표 낙찰가(시세 75% 기준, 만원)",
        "시세 대비 월세 수익률(%)",
    ]
    df = df.drop(columns=[c for c in sale_cols if c in df.columns])

    if sale_summary_df is not None and not sale_summary_df.empty:
        df = df.merge(sale_summary_df, on="시군구코드", how="left")
    else:
        df["매매_거래건수"] = 0
        df["평균 매매 시세(만원)"] = np.nan

    df["매매_거래건수"] = df["매매_거래건수"].fillna(0).astype(int)
    avg_sale = pd.to_numeric(df["평균 매매 시세(만원)"], errors="coerce")

    # 추천 목표 낙찰가 (시세 75% 기준, 만원)
    df["추천 목표 낙찰가(시세 75% 기준, 만원)"] = (avg_sale * (float(target_bid_ratio) / 100.0)).round(0)

    # 시세 대비 월세 수익률(%) = (평균 월세 * 12) / (평균 매매 시세 - 평균 보증금) * 100
    avg_rent = pd.to_numeric(df["평균 월세(만원)"], errors="coerce")
    avg_deposit = pd.to_numeric(df["평균 보증금(만원)"], errors="coerce").fillna(0.0)
    net_capital = avg_sale - avg_deposit
    df["시세 대비 월세 수익률(%)"] = np.where(
        avg_sale.notna() & (net_capital > 0),
        ((avg_rent * 12.0) / net_capital) * 100.0,
        np.nan,
    ).round(2)

    return df


# ====================================================================
# 6. 엑셀(.xlsx) 내보내기 (openpyxl 멀티시트 + 스타일링)
# ====================================================================

def _style_worksheet(ws) -> None:
    """엑셀 워크시트의 헤더 배경색, 테두리, 정렬, 틀 고정 및 열 너비를 자동 최적화합니다."""
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="맑은 고딕", size=10)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws.row_dimensions[1].height = 24

    col_widths: Dict[int, int] = {}
    for row_idx, row in enumerate(ws.iter_rows(min_row=1), start=1):
        for col_idx, cell in enumerate(row, start=1):
            if row_idx > 1:
                cell.font = body_font
                cell.border = thin_border
                if isinstance(cell.value, (int, float)):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            val_str = str(cell.value or "")
            est_len = sum(2 if ord(ch) > 127 else 1 for ch in val_str)
            col_widths[col_idx] = max(col_widths.get(col_idx, 10), min(est_len + 4, 48))

    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"
    if ws.max_row >= 2 and ws.max_column >= 1:
        ws.auto_filter.ref = ws.dimensions


def export_analysis_to_excel(
    top_sigungu_df: pd.DataFrame,
    all_sigungu_df: pd.DataFrame,
    all_dong_df: pd.DataFrame,
    df_monthly: pd.DataFrame,
    filter_summary: Dict[str, object],
) -> bytes:
    """
    분석 결과를 5개 시트로 구성된 엑셀(.xlsx) 바이너리 데이터로 생성합니다.
    - 시트 1: TOP20_유망지역(시군구) — 평균 매매 시세 · 추천 목표 낙찰가 · 시세 대비 월세 수익률 포함
    - 시트 2: TOP20_유망읍면동
    - 시트 3: 전체_시군구_순위
    - 시트 4: 필터링_실거래원본 (최대 50,000건)
    - 시트 5: 분석조건_요약
    """
    output = BytesIO()

    common_cols = [
        "순위",
        "시/도",
        "시/군/구",
        "읍/면/동",
        "주력 유형",
        "월세 활성도 점수",
        "월세 거래건수",
        "월세 비중(%)",
        "평균 보증금(만원)",
        "평균 월세(만원)",
        "평균 매매 시세(만원)",
        "추천 목표 낙찰가(시세 75% 기준, 만원)",
        "시세 대비 월세 수익률(%)",
        "연간 월세 환산(만원)",
        "최근 1개월 증감률(%)",
        "아파트_건수",
        "빌라_건수",
        "오피스텔_건수",
        "네이버 부동산",
    ]

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        c1 = [c for c in common_cols if c in top_sigungu_df.columns]
        top_sigungu_df[c1].to_excel(writer, sheet_name="TOP20_유망지역_시군구", index=False)

        if not all_dong_df.empty:
            c2 = [c for c in common_cols if c in all_dong_df.columns]
            all_dong_df.head(20)[c2].to_excel(writer, sheet_name="TOP20_유망지역_읍면동", index=False)

        c3 = [c for c in common_cols if c in all_sigungu_df.columns]
        all_sigungu_df[c3].to_excel(writer, sheet_name="전체_시군구_순위", index=False)

        df_monthly.head(50000).to_excel(writer, sheet_name="필터링_실거래원본", index=False)

        meta_df = pd.DataFrame(
            [{"항목": k, "설정값": str(v)} for k, v in filter_summary.items()]
        )
        meta_df.to_excel(writer, sheet_name="분석조건_요약", index=False)

        for sheet_name in writer.sheets:
            _style_worksheet(writer.sheets[sheet_name])

    output.seek(0)
    return output.getvalue()
