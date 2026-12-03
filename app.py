"""
app.py
====================================================================
소액 부동산 경매 투자를 위한 권역별 초고속 월세 유망 지역 TOP 20 대시보드 (Streamlit)

실행 방법:
    streamlit run app.py
    (Windows에서 streamlit 명령 실행이 제한될 경우: python -m streamlit run app.py)

핵심 설계 원칙:
- 앱이 처음 열릴 때 절대 자동으로 API를 호출하지 않습니다.
  사용자가 권역과 조건을 선택하고 [데이터 조회 실행] 버튼을 눌렀을 때만 병렬 호출합니다.
- 조회 전 '예상 API 호출 건수 및 예상 소요 시간(초)'을 배지로 사전 안내합니다.
- `./cache/{권역명}_{유형}_{년월}.csv` 로컬 캐시로 재조회 시 0.1초 만에 즉시 로딩합니다.
- API 키가 없어도 선택한 권역(수도권·5대 광역시·개별 시·도 등)을 바로 체험할 수 있는
  '샘플 데이터로 미리보기' 버튼을 제공합니다.
"""

from __future__ import annotations

import json
import os
import uuid
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from dotenv import load_dotenv

from analyzer import (
    SCORE_WEIGHTS,
    analyze_beopjeongdong,
    analyze_regions,
    build_naver_land_url,
    compute_summary_metrics,
    enrich_with_sale_prices,
    export_analysis_to_excel,
    filter_rent_data,
    summarize_sale_prices,
)
from calculator import (
    HOLDING_2Y_PLUS,
    HOLDING_PERIOD_OPTIONS,
    HOUSING_MULTI,
    HOUSING_TAX_STATUS_OPTIONS,
    RENTAL_TAX_COMPREHENSIVE,
    RENTAL_TAX_METHOD_OPTIONS,
    RENTAL_TAX_SEPARATE,
    REPAYMENT_EQUAL_INSTALLMENT,
    REPAYMENT_INTEREST_ONLY,
    REPAYMENT_OPTIONS,
    SEPARATE_EXPENSE_OPTIONS,
    TAX_RATE_OPTIONS,
    build_funding_structure,
    build_interest_sensitivity_table,
    calculate_after_tax_simulation,
    calculate_auction_roi,
    compute_target_winning_bid,
    export_candidates_to_excel,
    format_krw_manwon,
)
from data_fetcher import (
    ApiAuthError,
    ApiRequestError,
    ApiTrafficLimitError,
    MAX_WORKERS,
    MODE_CAPITAL,
    MODE_CUSTOM_SIDO,
    MODE_METRO5,
    MODE_REGIONAL,
    PROPERTY_TYPES,
    SUB_REGION_GROUPS,
    clear_cache,
    estimate_fetch_cost,
    extract_selected_codes,
    fetch_region_rent_data_parallel,
    fetch_top20_sale_data_parallel,
    filter_df_by_sigungu_codes,
    filter_sigungu_by_region,
    generate_sample_data,
    generate_sample_sale_data,
    get_cache_stats,
    load_cached_region_rent_data,
    load_cached_sale_data,
    load_sigungu_codes,
)


# ====================================================================
# 1. 환경 변수(.env) 로드 및 페이지 기본 설정
# ====================================================================

# .env 파일에서 DATA_GO_KR_API_KEY 자동 불러오기 (코드 내 하드코딩 절대 금지)
load_dotenv()

st.set_page_config(
    page_title="권역별 고속 월세 유망 지역 TOP 20 대시보드",
    page_icon="🏢",
    layout="wide",
    initial_sidebar_state="expanded",
)

# 대시보드 가독성을 높이는 경량 스타일
st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.4rem;
        padding-bottom: 2.5rem;
    }
    div[data-testid="stMetric"] {
        background-color: rgba(240, 245, 250, 0.72);
        border: 1px solid rgba(31, 78, 120, 0.15);
        border-radius: 12px;
        padding: 14px 18px;
    }
    .cost-badge {
        background-color: #EEF6FF;
        border: 1px solid #93C5FD;
        color: #1E3A8A;
        border-radius: 10px;
        padding: 10px 12px;
        font-size: 0.88rem;
        line-height: 1.5;
        margin-top: 6px;
        margin-bottom: 10px;
    }
    .cache-fast-badge {
        background-color: #ECFDF5;
        border: 1px solid #6EE7B7;
        color: #065F46;
        border-radius: 10px;
        padding: 10px 12px;
        font-size: 0.88rem;
        line-height: 1.5;
        margin-top: 6px;
        margin-bottom: 10px;
    }
    .sample-pill {
        display: inline-block;
        background-color: #FFF4E5;
        color: #B25E09;
        border: 1px solid #FFCC80;
        padding: 4px 12px;
        border-radius: 999px;
        font-size: 0.84rem;
        font-weight: 600;
        margin-bottom: 0.5rem;
    }
    .live-pill {
        display: inline-block;
        background-color: #E8F5E9;
        color: #1B5E20;
        border: 1px solid #A5D6A7;
        padding: 4px 12px;
        border-radius: 999px;
        font-size: 0.84rem;
        font-weight: 600;
        margin-bottom: 0.5rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ====================================================================
# 2. 법정동 코드 캐시 로더 · 입찰 후보 영구 저장소 · 세션 상태 초기화
# ====================================================================

SAVED_CANDIDATES_PATH = Path("./cache/saved_candidates.json")


def load_saved_candidates(path: Path = SAVED_CANDIDATES_PATH) -> List[Dict[str, object]]:
    """`./cache/saved_candidates.json`에 저장된 관심 입찰 후보 목록을 안전하게 불러옵니다."""
    if not path.exists():
        return []
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(raw, list):
            return [item for item in raw if isinstance(item, dict)]
    except Exception:
        pass
    return []


def save_candidates_to_disk(
    candidates: List[Dict[str, object]],
    path: Path = SAVED_CANDIDATES_PATH,
) -> None:
    """관심 입찰 후보 목록을 `./cache/saved_candidates.json`에 자동 저장합니다."""
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(
            json.dumps(candidates, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except Exception:
        pass


def add_candidate_item(item: Dict[str, object]) -> None:
    """새 입찰 후보를 세션 상태와 로컬 JSON 파일에 즉시 추가합니다."""
    candidates: List[Dict[str, object]] = list(st.session_state.get("saved_candidates") or [])
    entry = dict(item)
    entry.setdefault("id", uuid.uuid4().hex[:10])
    entry.setdefault("저장일시", datetime.now().strftime("%Y-%m-%d %H:%M"))
    candidates.append(entry)
    st.session_state["saved_candidates"] = candidates
    save_candidates_to_disk(candidates)


def remove_candidate_item(item_id: str) -> None:
    """선택한 ID의 후보를 세션 상태와 로컬 JSON 파일에서 삭제합니다."""
    candidates: List[Dict[str, object]] = [
        c for c in (st.session_state.get("saved_candidates") or []) if str(c.get("id")) != str(item_id)
    ]
    st.session_state["saved_candidates"] = candidates
    save_candidates_to_disk(candidates)


def clear_all_candidates() -> None:
    """저장된 모든 관심 입찰 후보를 초기화하고 로컬 JSON 파일에도 반영합니다."""
    st.session_state["saved_candidates"] = []
    save_candidates_to_disk([])


@st.cache_data(show_spinner=False, ttl=3600)
def cached_load_sigungu() -> pd.DataFrame:
    """전국 시군구 5자리 법정동 코드를 Streamlit 메모리에 캐싱해 빠르게 반환합니다."""
    return load_sigungu_codes()


def init_session_state() -> None:
    """수집된 전월세·매매 데이터, 권역 메타정보, 경매 계산기 및 입찰 후보함 상태를 초기화합니다."""
    defaults = {
        "raw_df": None,
        "fetch_stats": None,
        "sale_df": None,
        "sale_stats": None,
        "is_sample": False,
        "collected_types": [],
        "collected_region_label": "",
        "collected_region_key": "",
        "collected_codes": [],
        "collected_months": 2,
        "selected_codes": [],
        "active_region_sig": None,
        "region_change_notice": "",
        # [탭 2] 경매 실투자금 & 수익률 계산기 연동 상태값
        "calc_winning_bid": 12000,
        "calc_market_price": None,
        "calc_target_bid_ratio": 75,
        "calc_deposit": 1000,
        "calc_monthly_rent": 65.0,
        "calc_region_selector": "(직접 입력)",
        "calc_linked_meta": None,
        "calc_expected_sale_price": 13800,
        "calc_candidate_region_name": "",
        "calc_candidate_memo": "",
    }
    for key, val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = val

    # [탭 3] 관심 입찰 후보군 목록 (앱 재시작 시에도 ./cache/saved_candidates.json에서 자동 복원)
    if "saved_candidates" not in st.session_state:
        st.session_state["saved_candidates"] = load_saved_candidates()


init_session_state()
sigungu_df = cached_load_sigungu()
all_sido_list = sorted(sigungu_df["시도명"].dropna().unique().tolist())


# ====================================================================
# 3. Plotly 시각화 차트 생성 함수
# ====================================================================

def build_volume_bar_chart(top_df: pd.DataFrame, selected_types: List[str], unit_label: str) -> go.Figure:
    """
    유망 지역 TOP 20의 부동산 유형별(소형 아파트·빌라·오피스텔) 월세 거래량을
    누적 막대 차트(Stacked Bar Chart)로 비교합니다.
    """
    type_series = [
        ("A01", "아파트_건수", "소형 아파트", "#2563EB"),
        ("C03", "빌라_건수", "빌라(연립/다세대)", "#10B981"),
        ("D02", "오피스텔_건수", "오피스텔", "#F59E0B"),
    ]

    fig = go.Figure()
    for code, col_name, label, color in type_series:
        if code in selected_types and col_name in top_df.columns:
            fig.add_trace(
                go.Bar(
                    name=label,
                    x=top_df["지역명"],
                    y=top_df[col_name],
                    marker_color=color,
                    hovertemplate=f"<b>%{{x}}</b><br>{label}: %{{y:,}}건<extra></extra>",
                )
            )

    fig.update_layout(
        barmode="stack",
        title=f"유망 지역 TOP {len(top_df)} ({unit_label}) · 유형별 월세 거래량 비교",
        xaxis_title=f"{unit_label} (활성도 점수 순)",
        yaxis_title="월세 거래건수 (건)",
        xaxis_tickangle=-35,
        legend_title="부동산 유형",
        hovermode="x unified",
        height=450,
        margin=dict(l=20, r=20, t=55, b=85),
    )
    return fig


def build_volume_vs_rent_scatter(top_df: pd.DataFrame, unit_label: str) -> go.Figure:
    """
    월세 거래량(X축: 공실 방어력)과 평균 월세 단가(Y축: 현금흐름 수익성)의 관계를
    버블 산점도로 시각화합니다.
    """
    color_map = {
        "소형 아파트": "#2563EB",
        "빌라(연립/다세대)": "#10B981",
        "오피스텔": "#F59E0B",
    }

    fig = px.scatter(
        top_df,
        x="월세 거래건수",
        y="평균 월세(만원)",
        size="월세 비중(%)",
        color="주력 유형",
        color_discrete_map=color_map,
        text="지역명",
        hover_data={
            "순위": True,
            "월세 활성도 점수": ":.1f",
            "평균 보증금(만원)": ":,",
            "월세 비중(%)": ":.1f",
            "최근 1개월 증감률(%)": ":.1f",
            "지역명": False,
        },
        size_max=40,
        title=f"{unit_label}별 월세 거래량 vs 평균 월세 단가 포지셔닝 맵",
    )

    mean_vol = float(top_df["월세 거래건수"].mean())
    mean_rent = float(top_df["평균 월세(만원)"].mean())
    fig.add_vline(
        x=mean_vol,
        line_dash="dot",
        line_color="rgba(100,116,139,0.65)",
        annotation_text=f"평균 거래량 ({mean_vol:.0f}건)",
        annotation_position="top right",
    )
    fig.add_hline(
        y=mean_rent,
        line_dash="dot",
        line_color="rgba(100,116,139,0.65)",
        annotation_text=f"평균 월세 ({mean_rent:.1f}만원)",
        annotation_position="bottom right",
    )

    fig.update_traces(textposition="top center", textfont_size=10)
    fig.update_layout(
        xaxis_title="월세 거래건수 (건) → 많을수록 공실 방어력 우수",
        yaxis_title="평균 월세액 (만원) → 높을수록 현금흐름 유리",
        legend_title="주력 부동산 유형",
        height=480,
        margin=dict(l=20, r=20, t=55, b=40),
    )
    return fig


def build_type_comparison_chart(df_monthly: pd.DataFrame) -> go.Figure:
    """선택된 권역 내 부동산 유형별(아파트/빌라/오피스텔) 평균 월세 단가를 비교합니다."""
    type_summary = (
        df_monthly.groupby("부동산유형", as_index=False)
        .agg(
            거래건수=("월세", "size"),
            평균월세=("월세", "mean"),
            평균보증금=("보증금", "mean"),
            평균면적=("전용면적", "mean"),
        )
        .round({"평균월세": 1, "평균보증금": 0, "평균면적": 1})
    )

    fig = px.bar(
        type_summary,
        x="부동산유형",
        y="평균월세",
        color="부동산유형",
        text="평균월세",
        color_discrete_map={
            "소형 아파트": "#2563EB",
            "빌라(연립/다세대)": "#10B981",
            "오피스텔": "#F59E0B",
        },
        hover_data={"거래건수": ":,", "평균보증금": ":,.0f", "평균면적": ":.1f"},
        title="부동산 유형별 평균 월세 단가 (만원) 비교",
    )
    fig.update_traces(texttemplate="%{text:.1f}만원", textposition="outside")
    fig.update_layout(
        showlegend=False,
        xaxis_title="부동산 유형",
        yaxis_title="평균 월세액 (만원)",
        height=370,
        margin=dict(l=20, r=20, t=55, b=30),
    )
    return fig


def build_funding_bar_chart(funding_df: pd.DataFrame, total_cost: float) -> go.Figure:
    """
    경매 총 소요 자금(낙찰가 + 취득세 + 부대비용) 중
    경락잔금대출 · 임차인 보증금 · 내 실투자금 비중을 Plotly 가로 누적 막대 차트로 시각화합니다.
    """
    fig = go.Figure()
    for _, row in funding_df.iterrows():
        amt = float(row["금액(만원)"])
        pct = float(row["비중(%)"])
        label = str(row["항목"])
        # 비중이 10% 이상일 때만 막대 내부에 텍스트를 표시해 글자 겹침 방지
        bar_text = f"{label}<br>{amt:,.0f}만 ({pct:.1f}%)" if pct >= 11.0 else (f"{pct:.0f}%" if pct >= 5.0 else "")
        fig.add_trace(
            go.Bar(
                name=label,
                y=["자금 조달 구조"],
                x=[amt],
                orientation="h",
                marker_color=str(row["색상"]),
                text=[bar_text],
                textposition="inside",
                insidetextanchor="middle",
                textfont=dict(color="white", size=12),
                hovertemplate=(
                    f"<b>{label}</b><br>"
                    f"금액: {amt:,.1f}만 원<br>"
                    f"비중: {pct:.1f}%<extra></extra>"
                ),
            )
        )

    fig.update_layout(
        barmode="stack",
        title=f"자금 조달 구조 (총 소요 자금: {format_krw_manwon(total_cost)})",
        xaxis_title="금액 (만 원)",
        yaxis_visible=False,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5),
        height=195,
        margin=dict(l=10, r=10, t=65, b=35),
    )
    return fig


# ====================================================================
# 4. 사이드바 구성 (인증키 · 권역 프리셋 · 기간 · 유형 · 필터 · 예상비용 · 실행)
# ====================================================================

def load_default_api_key() -> Tuple[str, str]:
    """
    공공데이터포털 인증키 기본값을 안전하게 불러옵니다.
    - 1순위: Streamlit Cloud Secrets (`st.secrets["DATA_GO_KR_API_KEY"]`)
    - 2순위: 로컬 `.env` / 시스템 환경 변수 (`DATA_GO_KR_API_KEY`)
    로컬 환경에 `.streamlit/secrets.toml` 파일이 없어도 예외 없이 동작합니다.
    """
    try:
        secret_key = str(st.secrets.get("DATA_GO_KR_API_KEY", "")).strip()
        if secret_key and "여기에_" not in secret_key:
            return secret_key, "secrets"
    except Exception:
        pass

    env_key = os.getenv("DATA_GO_KR_API_KEY", "").strip()
    if env_key and "여기에_" not in env_key:
        return env_key, "env"

    return "", ""


with st.sidebar:
    st.header("⚙️ 권역별 고속 분석 설정")

    # 1) 공공데이터포털 인증키(Decoding Key) 입력창 (st.secrets -> .env -> 직접 입력 순)
    default_api_key, api_key_source = load_default_api_key()

    api_key = st.text_input(
        "🔑 공공데이터포털 인증키 (Decoding Key)",
        value=default_api_key,
        type="password",
        placeholder="공공데이터포털 일반 인증키(Decoding) 입력",
        help=(
            "공공데이터포털(data.go.kr)에서 발급받은 일반 인증키(Decoding)를 입력하세요. "
            "Streamlit Cloud의 Secrets 또는 로컬 `.env` 파일에 `DATA_GO_KR_API_KEY`를 설정하면 자동으로 입력됩니다."
        ),
    )
    if api_key_source == "secrets":
        st.caption("✅ Streamlit Secrets(`DATA_GO_KR_API_KEY`)에서 인증키를 자동으로 불러왔습니다.")
    elif api_key_source == "env":
        st.caption("✅ `.env` 파일에서 인증키를 자동으로 불러왔습니다.")

    st.divider()

    # 2) 조회 권역 선택 라디오 버튼 (4가지 권역 프리셋)
    st.subheader("🗺️ 1. 조회 권역 선택")
    region_mode = st.radio(
        "분석할 권역 그룹",
        options=[
            MODE_CAPITAL,       # 권역 1: 수도권 (서울·경기·인천)
            MODE_METRO5,        # 권역 2: 지방 5대 광역시
            MODE_REGIONAL,      # 권역 3: 충청/강원/영남/호남·제주권
            MODE_CUSTOM_SIDO,   # 권역 4: 개별 시·도 직접 선택
        ],
        index=0,
        help="전국 250개 시·군·구를 한 번에 호출하지 않고, 원하는 권역만 선별해 초고속 병렬 수집합니다.",
    )

    selected_sub_regions: List[str] = []
    selected_sidos: List[str] = []

    if region_mode == MODE_REGIONAL:
        selected_sub_regions = st.multiselect(
            "세부 지방 권역 선택 (다중 선택 가능)",
            options=list(SUB_REGION_GROUPS.keys()),
            default=["충청권"],
        )
    elif region_mode == MODE_CUSTOM_SIDO:
        default_custom = ["경기도"] if "경기도" in all_sido_list else all_sido_list[:1]
        selected_sidos = st.multiselect(
            "개별 시·도 선택 (단독 또는 다중 선택)",
            options=all_sido_list,
            default=default_custom,
            help="예: '경기도'만 또는 '인천광역시'만 단독으로 초고속 분석할 수 있습니다.",
        )

    target_sigungu_df, region_key, region_display_label = filter_sigungu_by_region(
        sigungu_df=sigungu_df,
        region_mode=region_mode,
        selected_sub_regions=selected_sub_regions,
        selected_sidos=selected_sidos,
    )
    # 최종 선택된 시·군·구 5자리 코드 리스트를 즉시 도출 및 세션 상태 갱신 (이전 권역 코드 잔류 방지)
    selected_codes: List[str] = extract_selected_codes(target_sigungu_df)
    st.session_state["selected_codes"] = selected_codes
    st.caption(f"선택된 시·군·구 수: **{len(selected_codes)}개** (캐시 키: `{region_key}`)")

    st.divider()

    # 3) 조회 기간 (기본 최근 2개월, 1~6개월 선택 가능)
    st.subheader("📅 2. 조회 기간 및 부동산 유형")
    months = st.slider(
        "최근 조회 기간 (개월)",
        min_value=1,
        max_value=6,
        value=2,
        step=1,
        help="기본값은 트래픽과 속도를 최적화한 최근 2개월입니다 (최근 1개월 증감률 비교 가능).",
    )

    # 4) 부동산 유형 다중 선택 체크박스
    chk_apt = st.checkbox("소형 아파트 (A01)", value=True)
    chk_villa = st.checkbox("빌라 · 연립/다세대 (C03)", value=True)
    chk_offi = st.checkbox("오피스텔 (D02)", value=True)

    selected_types: List[str] = []
    if chk_apt:
        selected_types.append("A01")
    if chk_villa:
        selected_types.append("C03")
    if chk_offi:
        selected_types.append("D02")

    st.divider()

    # 5) 소액 경매 맞춤 필터 (전용면적 상한선 기본 60㎡, 보증금 상한선 기본 3,000만 원)
    st.subheader("🎯 3. 소액 경매 필터")
    area_range = st.slider(
        "📐 전용면적 범위 (㎡)",
        min_value=10,
        max_value=85,
        value=(10, 60),
        step=1,
        help="소형 매물 기준 기본 상한선은 60㎡(약 18평)입니다.",
    )
    min_area, max_area = float(area_range[0]), float(area_range[1])

    max_deposit = st.slider(
        "💰 보증금 상한선 (만 원)",
        min_value=500,
        max_value=10000,
        value=3000,
        step=500,
        help="소액 경매 투자 기준 기본 보증금 상한선은 3,000만 원입니다.",
    )
    st.caption(f"필터: **{min_area:.0f}~{max_area:.0f}㎡** · 보증금 **{max_deposit:,}만 원 이하** · 월세 > 0")

    st.divider()

    # 6) 예상 API 호출 건수 및 예상 소요 시간 안내 배지 + [데이터 조회 실행] 버튼
    use_cache = st.checkbox("⚡ 로컬 CSV 캐시 재사용 (동일 조건 0.1초 로드)", value=True)
    cost = estimate_fetch_cost(
        target_sigungu_df=target_sigungu_df,
        selected_types=selected_types,
        months=months,
        region_key=region_key,
        use_cache=use_cache,
    )
    ym_list = cost["ym_list"]
    period_str = f"{ym_list[0][:4]}.{ym_list[0][4:]} ~ {ym_list[-1][:4]}.{ym_list[-1][4:]}"

    if cost["estimated_api_calls"] == 0 and cost["cached_files"] > 0:
        st.markdown(
            f'<div class="cache-fast-badge">'
            f'⚡ <b>예상 API 호출 건수: 0건 (캐시 100% 적중!)</b><br>'
            f'예상 소요 시간: <b>약 0.1초</b> · 조회 기간: {period_str}'
            f"</div>",
            unsafe_allow_html=True,
        )
    else:
        cache_note = f" (캐시 적중 {cost['cached_files']}개 생략)" if cost["cached_files"] > 0 else ""
        st.markdown(
            f'<div class="cost-badge">'
            f'📡 <b>예상 API 호출 건수: 약 {cost["estimated_api_calls"]:,}건</b>{cache_note}<br>'
            f'⏱️ 예상 소요 시간: <b>약 {cost["estimated_seconds"]:.1f}초</b> ({MAX_WORKERS}스레드 병렬)<br>'
            f'📅 대상 월: {period_str}'
            f"</div>",
            unsafe_allow_html=True,
        )

    run_live_btn = st.button(
        "🚀 데이터 조회 실행",
        type="primary",
        width="stretch",
        help="버튼을 눌렀을 때만 공공데이터포털 OpenAPI를 병렬 호출합니다.",
    )
    run_sample_btn = st.button(
        "🧪 샘플 데이터로 미리보기",
        width="stretch",
        help="API 키가 없어도 현재 선택한 권역의 분석 화면을 즉시 체험합니다.",
    )

    # 로컬 캐시 관리 영역
    with st.expander("💾 로컬 캐시(`./cache/`) 관리", expanded=False):
        cache_info = get_cache_stats()
        st.caption(f"저장된 권역 캐시 파일: **{cache_info['total']}개**")
        if cache_info["files"]:
            st.code("\n".join(cache_info["files"][:10]), language="text")
        if st.button("🗑️ 캐시 전체 삭제", width="stretch"):
            removed = clear_cache()
            st.success(f"캐시 파일 {removed}개를 삭제했습니다.")
            st.rerun()


# ====================================================================
# 5. 메인 화면 헤더 및 버튼 이벤트 처리 (자동 API 호출 절대 금지)
# ====================================================================

st.title("🏢 소액 부동산 경매 · 권역별 고속 월세 유망 지역 TOP 20")
st.markdown(
    "선택한 권역(**수도권 · 지방 5대 광역시 · 지방 권역 · 개별 시·도**)의 "
    "**소형 아파트(`A01`) · 빌라(`C03`) · 오피스텔(`D02`)** 월세 실거래 데이터를 "
    "`ThreadPoolExecutor` 병렬 수집으로 빠르게 분석해 공실 방어력과 수익성이 높은 유망 지역을 찾습니다."
)


def _clear_loaded_region_data(notice: str = "") -> None:
    """권역 변경 시 이전 권역의 조회 데이터와 시·군·구 코드가 잔류하지 않도록 즉시 초기화합니다."""
    st.session_state["raw_df"] = None
    st.session_state["fetch_stats"] = None
    st.session_state["sale_df"] = None
    st.session_state["sale_stats"] = None
    st.session_state["collected_types"] = []
    st.session_state["collected_codes"] = []
    st.session_state["collected_region_key"] = ""
    st.session_state["collected_region_label"] = ""
    st.session_state["region_change_notice"] = notice


def trigger_sample_preview(target_codes: List[str]) -> None:
    """
    선택한 권역(`target_codes`)에 맞춰 1단계 전월세 샘플 데이터를 생성하고,
    추출된 TOP 20 유망 시·군·구에 대해 2단계 매매 시세 샘플 데이터까지 함께 생성합니다.
    """
    if not selected_types:
        st.error("⚠️ 사이드바에서 최소 1개 이상의 부동산 유형을 선택해 주세요.")
        return
    if not target_codes or target_sigungu_df.empty:
        st.error("⚠️ 조회할 권역/시·도가 선택되지 않았습니다. 사이드바에서 지역을 선택해 주세요.")
        return

    # 1단계: 선택 권역 시·군·구 코드 기준 전월세 샘플 데이터 생성 및 TOP 20 시·군·구 추출
    sample_df, stats = generate_sample_data(
        target_sigungu_df=target_sigungu_df,
        region_key=region_key,
        months=months,
        selected_codes=target_codes,
    )
    area_all, monthly = filter_rent_data(
        raw_df=sample_df,
        selected_types=selected_types,
        min_area=min_area,
        max_area=max_area,
        max_deposit=max_deposit,
        selected_codes=target_codes,
    )
    top20_sg, _ = analyze_regions(
        area_all,
        monthly,
        selected_types,
        top_n=20,
        selected_codes=target_codes,
    )

    # 2단계: 추출된 TOP 20 유망 시·군·구 대상 최근 3개월 매매 시세 샘플 생성
    sample_sale_df, sale_stats = generate_sample_sale_data(
        top20_sg,
        sale_months=3,
        selected_codes=target_codes,
    )

    st.session_state["raw_df"] = sample_df
    st.session_state["fetch_stats"] = stats
    st.session_state["sale_df"] = sample_sale_df
    st.session_state["sale_stats"] = sale_stats
    st.session_state["is_sample"] = True
    st.session_state["collected_types"] = ["A01", "C03", "D02"]
    st.session_state["collected_codes"] = list(target_codes)
    st.session_state["collected_region_key"] = region_key
    st.session_state["collected_region_label"] = region_display_label
    st.session_state["collected_months"] = months
    st.session_state["region_change_notice"] = ""


def sync_region_selection_state(target_codes: List[str]) -> None:
    """
    사이드바의 '1. 조회 권역 선택'(라디오 버튼 / 세부 권역 / 개별 시·도 멀티셀렉트)이 변경되었을 때
    이전 권역의 시·군·구 데이터가 메인 화면에 남거나 섞이지 않도록 세션 상태를 즉시 동기화합니다.
    (외부 API는 절대 자동 호출하지 않으며, 샘플 모드 재생성 또는 로컬 CSV 캐시 100% 적중 시에만 0 API 호출로 갱신)
    """
    current_sig = (region_mode, region_key, tuple(sorted(target_codes)))
    prev_sig = st.session_state.get("active_region_sig")
    region_changed = prev_sig is not None and prev_sig != current_sig
    st.session_state["active_region_sig"] = current_sig

    if not target_codes:
        if st.session_state["raw_df"] is not None:
            _clear_loaded_region_data(
                notice="⚠️ 조회할 권역/시·도가 선택되지 않았습니다. 사이드바에서 지역을 선택해 주세요."
            )
        return

    collected_codes_set = set(st.session_state.get("collected_codes") or [])
    target_codes_set = set(target_codes)

    # 1) 샘플 미리보기 모드일 때는 권역(또는 기간) 변경 시 즉시 새 권역 샘플로 갱신 (API 호출 0건)
    if st.session_state.get("is_sample"):
        needs_sample_refresh = (
            region_changed
            or st.session_state["raw_df"] is None
            or target_codes_set != collected_codes_set
            or st.session_state.get("collected_months") != months
        )
        if needs_sample_refresh and selected_types:
            trigger_sample_preview(target_codes)
        return

    # 2) 실거래가 조회 모드에서 권역이 변경된 경우
    if st.session_state["raw_df"] is not None and (
        region_changed or target_codes_set != collected_codes_set
    ):
        # 2-a) 새 권역의 로컬 CSV 캐시가 100% 존재하는 경우 API 호출 없이 즉시 캐시 로드 + 후처리 필터링
        if (
            use_cache
            and selected_types
            and cost["estimated_api_calls"] == 0
            and cost["cached_files"] > 0
            and st.session_state.get("collected_region_key") != region_key
        ):
            cached_df, cached_stats = load_cached_region_rent_data(
                target_sigungu_df=target_sigungu_df,
                selected_types=selected_types,
                months=months,
                region_key=region_key,
                selected_codes=target_codes,
            )
            if cached_df is not None and cached_stats is not None:
                area_c, monthly_c = filter_rent_data(
                    raw_df=cached_df,
                    selected_types=selected_types,
                    min_area=min_area,
                    max_area=max_area,
                    max_deposit=max_deposit,
                    selected_codes=target_codes,
                )
                top20_c, _ = analyze_regions(
                    area_c,
                    monthly_c,
                    selected_types,
                    top_n=20,
                    selected_codes=target_codes,
                )
                sale_c, sale_c_stats = load_cached_sale_data(
                    top20_sigungu_df=top20_c,
                    selected_types=selected_types,
                    sale_months=3,
                    selected_codes=target_codes,
                )
                st.session_state["raw_df"] = cached_df
                st.session_state["fetch_stats"] = cached_stats
                st.session_state["sale_df"] = sale_c
                st.session_state["sale_stats"] = sale_c_stats
                st.session_state["collected_types"] = list(selected_types)
                st.session_state["collected_codes"] = list(target_codes)
                st.session_state["collected_region_key"] = region_key
                st.session_state["collected_region_label"] = region_display_label
                st.session_state["collected_months"] = months
                st.session_state["region_change_notice"] = ""
                return

        # 2-b) 기존 수집된 광역 권역의 하위 부분집합으로 좁힌 경우 (예: 수도권 -> 경기도)
        #      메모리 데이터를 유지하고 render_tab1에서 selected_codes 후처리 필터링만 즉시 적용
        if (
            target_codes_set.issubset(collected_codes_set)
            and st.session_state.get("collected_months") == months
        ):
            st.session_state["region_change_notice"] = ""
            return

        # 2-c) 기존 수집 데이터에 없는 새 권역으로 변경된 경우: 이전 권역 데이터 즉시 초기화 (타 지역 혼입 차단)
        _clear_loaded_region_data(
            notice=(
                f"🔄 조회 권역이 **{region_display_label}** (`{len(target_codes)}개 시·군·구`)로 변경되었습니다. "
                "이전 권역 데이터가 섞이지 않도록 화면을 초기화했습니다. "
                "새 권역의 데이터를 보려면 사이드바에서 **`🚀 데이터 조회 실행`** 또는 **`🧪 샘플 데이터로 미리보기`**를 눌러 주세요."
            )
        )


# 이벤트 1: 샘플 데이터로 미리보기
if run_sample_btn:
    trigger_sample_preview(selected_codes)

# 이벤트 2: [데이터 조회 실행] 버튼 클릭 시에만 2단계 병렬 API 호출
elif run_live_btn:
    if not selected_types:
        st.error("⚠️ 사이드바에서 분석할 부동산 유형을 최소 1개 이상 선택해 주세요.")
    elif not selected_codes or target_sigungu_df.empty:
        st.error("⚠️ 조회할 권역/시·도가 선택되지 않았습니다. 사이드바에서 지역을 선택해 주세요.")
    else:
        progress_bar = st.progress(0.0)
        status_box = st.empty()

        def _on_progress_stage1(done: int, total: int, msg: str) -> None:
            # 전체 진행률의 0% ~ 70%를 1단계(권역 전월세)에 할당
            ratio = 0.70 * min(1.0, max(0.0, done / max(total, 1)))
            progress_bar.progress(ratio)
            status_box.info(f"[1단계/2 · 전월세] {msg}")

        def _on_progress_stage2(done: int, total: int, msg: str) -> None:
            # 전체 진행률의 70% ~ 100%를 2단계(TOP 20 매매 시세)에 할당
            ratio = 0.70 + 0.30 * min(1.0, max(0.0, done / max(total, 1)))
            progress_bar.progress(min(1.0, ratio))
            status_box.info(f"[2단계/2 · TOP 20 매매 시세] {msg}")

        try:
            # [1단계] 선택 권역(`selected_codes`)의 전월세 실거래가 병렬 고속 수집 + 후처리 필터링
            collected_df, stats = fetch_region_rent_data_parallel(
                api_key=api_key,
                target_sigungu_df=target_sigungu_df,
                selected_types=selected_types,
                months=months,
                region_key=region_key,
                use_cache=use_cache,
                max_workers=MAX_WORKERS,
                progress_callback=_on_progress_stage1,
                selected_codes=selected_codes,
            )

            # [1단계 분석] 월세 유망 지역 TOP 20 시·군·구만 압축 추출 (트래픽 최적화)
            area_all_s1, monthly_s1 = filter_rent_data(
                raw_df=collected_df,
                selected_types=selected_types,
                min_area=min_area,
                max_area=max_area,
                max_deposit=max_deposit,
                selected_codes=selected_codes,
            )
            top20_sg_s1, _ = analyze_regions(
                area_all_s1,
                monthly_s1,
                selected_types,
                top_n=20,
                selected_codes=selected_codes,
            )

            # [2단계] 압축된 TOP 20 유망 시·군·구에 대해서만 최근 3개월 매매 실거래가 병렬 수집
            # (매매 API 미승인/권한 오류 시에도 앱을 멈추지 않고 warning 메시지만 안전하게 반환)
            sale_df, sale_stats = fetch_top20_sale_data_parallel(
                api_key=api_key,
                top20_sigungu_df=top20_sg_s1,
                selected_types=selected_types,
                sale_months=3,
                use_cache=use_cache,
                max_workers=MAX_WORKERS,
                progress_callback=_on_progress_stage2,
                selected_codes=selected_codes,
            )

            progress_bar.empty()
            status_box.empty()

            st.session_state["raw_df"] = collected_df
            st.session_state["fetch_stats"] = stats
            st.session_state["sale_df"] = sale_df
            st.session_state["sale_stats"] = sale_stats
            st.session_state["is_sample"] = False
            st.session_state["collected_types"] = list(selected_types)
            st.session_state["collected_codes"] = list(selected_codes)
            st.session_state["collected_region_key"] = region_key
            st.session_state["collected_region_label"] = region_display_label
            st.session_state["collected_months"] = months
            st.session_state["active_region_sig"] = (region_mode, region_key, tuple(sorted(selected_codes)))
            st.session_state["region_change_notice"] = ""

            sale_note = (
                f" · TOP 20 매매 {sale_stats['total_rows']:,}건 "
                f"(API {sale_stats['api_calls']}회 / 캐시 {sale_stats['cache_hits']}회)"
                if not sale_stats.get("warning")
                else " · (매매 시세 미연동 — 하단 안내 확인)"
            )
            st.success(
                f"✅ **[{region_display_label}]** 2단계 수집 완료! "
                f"전월세 **{stats['total_rows']:,}건** ({stats['elapsed_sec']}초){sale_note}"
            )

        except ApiAuthError as exc:
            progress_bar.empty()
            status_box.empty()
            st.error(f"🔑 **API 인증키 오류 또는 활용 신청 미완료 — 안전 중단됨**\n\n{exc}")
            st.info(
                "💡 **해결 체크리스트:**\n"
                "1. 공공데이터포털에서 **아파트 · 연립다세대 · 오피스텔 전월세 실거래가 자료 3종**을 모두 활용신청 하셨는지 확인하세요.\n"
                "2. 마이페이지의 **일반 인증키(Decoding)**를 정확히 입력했는지 확인하세요.\n"
                "3. API 키 없이 바로 화면을 보고 싶다면 **`🧪 샘플 데이터로 미리보기`** 버튼을 눌러보세요."
            )

        except ApiTrafficLimitError as exc:
            progress_bar.empty()
            status_box.empty()
            st.error(f"🚦 **공공데이터포털 일일 트래픽 초과 — 안전 중단됨**\n\n{exc}")

        except ApiRequestError as exc:
            progress_bar.empty()
            status_box.empty()
            st.error(f"🌐 **네트워크/서버 오류 — 안전 중단됨**\n\n{exc}")

        except Exception as exc:
            progress_bar.empty()
            status_box.empty()
            st.error(f"❌ 데이터 수집 중 예기치 않은 오류가 발생했습니다: {exc}")

else:
    # 버튼 클릭 외 사이드바 권역 변경 시 세션 상태 즉시 동기화
    sync_region_selection_state(selected_codes)


# ====================================================================
# 6. 메인 화면 3개 탭 구성 (TOP 20 / 경매 수익률 계산기 / 내 입찰 후보 비교함)
# ====================================================================

_saved_cnt = len(st.session_state.get("saved_candidates") or [])
tab1, tab2, tab3 = st.tabs(
    [
        "📊 권역별 월세 유망 지역 TOP 20",
        "🧮 경매 실투자금 & 수익률 계산기",
        f"📋 내 입찰 후보 비교함 ({_saved_cnt})",
    ]
)


def render_tab1_monthly_ranking(
    active_selected_codes: List[str],
    active_region_key: str,
    active_region_display: str,
) -> pd.DataFrame:
    """
    [탭 1] 기존 권역별 월세 유망 지역 TOP 20 대시보드를 렌더링하고,
    [탭 2] 계산기 시세 연동에 활용할 시·군·구 TOP 20 DataFrame을 반환합니다.
    (st.stop() 대신 return을 사용하여 탭 2가 항상 독립적으로 동작하도록 보장합니다.)
    """
    if not active_selected_codes:
        st.warning("⚠️ 조회할 권역/시·도가 선택되지 않았습니다. 왼쪽 사이드바에서 지역을 선택해 주세요.")
        return pd.DataFrame()

    # --- A) 아직 데이터를 조회/로드하지 않은 초기 대기 화면 (자동 API 호출 0건) ---
    if st.session_state["raw_df"] is None:
        if st.session_state.get("region_change_notice"):
            st.info(st.session_state["region_change_notice"])

        c1, c2 = st.columns([2, 1])

        with c1:
            st.subheader("👋 권역을 선택하고 조회를 시작해 보세요!")
            st.markdown(
                f"""
                현재 선택된 권역은 **{active_region_display}** (`{len(active_selected_codes)}개 시·군·구`)이며,
                **API 트래픽 보호를 위해 앱 실행 시 자동으로 데이터를 호출하지 않습니다.**

                1. **API 키가 없다면?** 아래 **`🧪 선택한 권역 샘플 데이터로 바로 체험하기`** 버튼을 눌러
                   수도권·5대 광역시·지방 권역별 분석 화면을 0.1초 만에 체험해 보세요.
                2. **최신 실거래가 분석:** 왼쪽 사이드바에 공공데이터포털 Decoding 인증키를 입력한 뒤
                   **`🚀 데이터 조회 실행`** 버튼을 누르면 `ThreadPoolExecutor({MAX_WORKERS}스레드)`로 병렬 고속 수집합니다.
                3. **재조회 시 0.1초 즉시 로드:** 한 번 수집된 권역은 `./cache/{{권역명}}_{{유형}}_{{년월}}.csv`에 자동 저장되어
                   다시 조회할 때 API 트래픽을 전혀 쓰지 않습니다.
                4. **경매 수익률 바로 계산하기:** 상단의 **`🧮 경매 실투자금 & 수익률 계산기`** 탭은
                   데이터 조회 전에도 언제든지 독립적으로 사용하실 수 있습니다!
                """
            )
            if st.button("🧪 선택한 권역 샘플 데이터로 바로 체험하기", type="primary"):
                trigger_sample_preview(active_selected_codes)
                st.rerun()

        with c2:
            st.info(
                "**📌 월세 활성도 종합 점수 산출 비중**\n\n"
                f"- 🔁 **월세 거래건수 (공실 방어력):** {int(SCORE_WEIGHTS['volume'] * 100)}%\n"
                f"- 📊 **전체 전월세 중 월세 비중:** {int(SCORE_WEIGHTS['ratio'] * 100)}%\n"
                f"- 💵 **평균 월세액 (현금흐름):** {int(SCORE_WEIGHTS['rent'] * 100)}%\n"
                f"- 📈 **최근 1개월 거래량 증감률:** {int(SCORE_WEIGHTS['growth'] * 100)}%\n\n"
                "※ 공식 공공데이터포털 API만 사용하며, 외부 사이트 크롤링은 일절 수행하지 않습니다."
            )
        return pd.DataFrame()

    # --- B) 실시간 소액 경매 필터링 및 시·군·구 / 읍·면·동 스코어링 ---
    # 세션/캐시에서 불러온 데이터에 대해서도 현재 선택된 시·군·구 코드(`active_selected_codes`)로 후처리 필터링 강제 적용
    raw_df: pd.DataFrame = filter_df_by_sigungu_codes(
        st.session_state["raw_df"], active_selected_codes
    )
    fetch_stats: dict = st.session_state["fetch_stats"] or {}
    sale_df: pd.DataFrame = (
        filter_df_by_sigungu_codes(st.session_state.get("sale_df"), active_selected_codes)
        if st.session_state.get("sale_df") is not None
        else pd.DataFrame()
    )
    sale_stats: dict = st.session_state.get("sale_stats") or {}
    is_sample: bool = st.session_state["is_sample"]
    collected_types: List[str] = st.session_state["collected_types"]
    active_region_label: str = active_region_display

    if is_sample:
        st.markdown(
            f'<div class="sample-pill">🧪 샘플 데이터 미리보기 · 권역: {active_region_label} '
            f'(전월세 {fetch_stats.get("start_ym", "")}~{fetch_stats.get("end_ym", "")} · '
            f'TOP 20 매매 {sale_stats.get("start_ym", "")}~{sale_stats.get("end_ym", "")})</div>',
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            f'<div class="live-pill">📡 국토부 실거래가 2단계 수집 완료 · 권역: {active_region_label} · '
            f'전월세 {fetch_stats.get("elapsed_sec", 0)}초 / TOP 20 매매 {sale_stats.get("elapsed_sec", 0)}초</div>',
            unsafe_allow_html=True,
        )

    # 매매 실거래가 API 활용신청 미완료 등의 경우 앱 중단 없이 친절한 안내 배너 출력
    if sale_stats.get("warning"):
        st.warning(f"🏠 **매매 시세 연동 안내:** {sale_stats['warning']}")

    if not selected_types:
        st.warning("⚠️ 사이드바에서 최소 1개 이상의 부동산 유형을 체크해 주세요.")
        return pd.DataFrame()

    missing_types = [t for t in selected_types if t not in collected_types]
    if missing_types and not is_sample:
        missing_names = ", ".join(PROPERTY_TYPES[t]["label"] for t in missing_types)
        st.warning(
            f"💡 새로 선택하신 **{missing_names}** 데이터는 아직 수집되지 않았습니다. "
            "왼쪽 사이드바의 **`🚀 데이터 조회 실행`** 버튼을 다시 눌러 추가로 수집해 주세요. "
            "(기존 수집 유형은 로컬 캐시에서 즉시 재사용됩니다.)"
        )

    df_area_all, df_monthly = filter_rent_data(
        raw_df=raw_df,
        selected_types=selected_types,
        min_area=min_area,
        max_area=max_area,
        max_deposit=max_deposit,
        selected_codes=active_selected_codes,
    )

    if df_monthly.empty:
        if raw_df.empty:
            st.warning(
                f"🔍 현재 선택하신 권역(**{active_region_label}**)에 해당하는 거래 데이터가 없습니다. "
                "사이드바에서 **`🚀 데이터 조회 실행`** 또는 **`🧪 샘플 데이터로 미리보기`**를 눌러 데이터를 조회해 주세요."
            )
        else:
            st.warning(
                "🔍 현재 필터 조건(전용면적·보증금 상한선·부동산 유형)을 만족하는 월세 거래가 없습니다. "
                "사이드바에서 보증금 상한선이나 전용면적 범위를 조금 넓혀 보세요."
            )
        return pd.DataFrame()

    top20_sigungu, all_sigungu = analyze_regions(
        df_area_all=df_area_all,
        df_monthly=df_monthly,
        selected_types=selected_types,
        top_n=20,
        selected_codes=active_selected_codes,
    )
    top20_dong, all_dong = analyze_beopjeongdong(
        df_area_all=df_area_all,
        df_monthly=df_monthly,
        selected_types=selected_types,
        min_tx_count=3,
        top_n=20,
        selected_codes=active_selected_codes,
    )

    # 2단계 매매 시세 결합: 사이드바와 동일한 전용면적·유형·권역 조건 + 상·하위 5% 이상치 제외 절사평균
    sale_summary_df = summarize_sale_prices(
        sale_df=sale_df,
        selected_types=selected_types,
        min_area=min_area,
        max_area=max_area,
        selected_codes=active_selected_codes,
    )
    top20_sigungu = enrich_with_sale_prices(top20_sigungu, sale_summary_df, target_bid_ratio=75.0)
    all_sigungu = enrich_with_sale_prices(all_sigungu, sale_summary_df, target_bid_ratio=75.0)
    top20_dong = enrich_with_sale_prices(top20_dong, sale_summary_df, target_bid_ratio=75.0)
    all_dong = enrich_with_sale_prices(all_dong, sale_summary_df, target_bid_ratio=75.0)

    # --- C) 상단 요약 카드 (st.metric) ---
    rank_unit = st.radio(
        "📊 TOP 20 순위 집계 단위",
        options=["읍·면·동 단위 TOP 20 (정밀 입지 타겟)", "시·군·구 단위 TOP 20 (권역 전체 비교)"],
        horizontal=True,
    )
    is_dong_mode = rank_unit.startswith("읍·면·동")

    active_top20 = top20_dong if is_dong_mode else top20_sigungu
    active_all_ranked = all_dong if is_dong_mode else all_sigungu
    unit_short = "읍·면·동" if is_dong_mode else "시·군·구"

    kpi = compute_summary_metrics(
        df_area_all=df_area_all,
        df_monthly=df_monthly,
        ranked_df=active_all_ranked,
        is_dong_level=is_dong_mode,
    )

    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.metric(
            label=f"🏆 {active_region_label} 1위 ({unit_short})",
            value=kpi["top1_region"],
            delta=f"종합 {kpi['top1_score']:.1f}점 · 월세 {kpi['top1_tx_count']:,}건",
        )
    with m2:
        st.metric(
            label="💰 권역 평균 월세액",
            value=f"{kpi['avg_monthly_rent']:.1f}만 원",
            delta=f"평균 보증금 {kpi['avg_deposit']:,}만 원",
            delta_color="off",
        )
    with m3:
        st.metric(
            label="📊 분석된 소액 월세 거래건수",
            value=f"{kpi['total_monthly_tx']:,}건",
            delta=f"전체 전월세 중 월세 비중 {kpi['overall_rent_ratio']:.1f}%",
            delta_color="off",
        )
    with m4:
        st.metric(
            label=f"📍 분석된 {unit_short} 수",
            value=f"{kpi['analyzed_units']:,}곳",
            delta=f"기간 {fetch_stats.get('start_ym', ym_list[0])}~{fetch_stats.get('end_ym', ym_list[-1])}",
            delta_color="off",
        )

    st.markdown("---")

    # --- D) 중단: 유망 지역 TOP 20 테이블 (매매 시세 · 추천 목표 낙찰가 · 네이버 부동산 링크 포함) ---
    selected_type_names = ", ".join(PROPERTY_TYPES[t]["label"] for t in selected_types)
    st.subheader(f"🔥 {active_region_label} · 소액 경매 월세 유망 지역 TOP {len(active_top20)} ({unit_short})")
    st.caption(
        f"적용 조건: **{selected_type_names}** | 전용면적 **{min_area:.0f}~{max_area:.0f}㎡** | "
        f"보증금 **{max_deposit:,}만 원 이하** | 매매 시세는 최근 3개월 소형 거래 중 상·하위 5% 이상치를 제외한 평균이며, 거래 0건 지역은 빈 칸으로 표시됩니다."
    )

    table_cols = [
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
        "최근 1개월 증감률(%)",
        "네이버 부동산",
    ]

    st.dataframe(
        active_top20[table_cols],
        width="stretch",
        hide_index=True,
        height=560,
        column_config={
            "순위": st.column_config.NumberColumn("순위", format="%d위", width="small"),
            "시/도": st.column_config.TextColumn("시/도", width="small"),
            "시/군/구": st.column_config.TextColumn("시/군/구", width="medium"),
            "읍/면/동": st.column_config.TextColumn(
                "읍/면/동" if is_dong_mode else "핵심 읍/면/동",
                width="medium",
            ),
            "주력 유형": st.column_config.TextColumn("주력 유형", width="medium"),
            "월세 활성도 점수": st.column_config.ProgressColumn(
                "활성도 점수",
                help="거래량(40%) + 월세비중(25%) + 평균월세(20%) + 최근1개월증감률(15%)",
                min_value=0,
                max_value=100,
                format="%.1f점",
            ),
            "월세 거래건수": st.column_config.NumberColumn("월세 거래건수", format="%d건"),
            "월세 비중(%)": st.column_config.NumberColumn("월세 비중", format="%.1f%%"),
            "평균 보증금(만원)": st.column_config.NumberColumn("평균 보증금", format="%d만원"),
            "평균 월세(만원)": st.column_config.NumberColumn("평균 월세", format="%.1f만원"),
            "평균 매매 시세(만원)": st.column_config.NumberColumn(
                "평균 매매 시세",
                help="최근 3개월 동일 전용면적 소형 매매 거래 중 상·하위 5% 이상치를 제외한 절사평균 (거래 0건 시 빈칸)",
                format="%,.0f만원",
            ),
            "추천 목표 낙찰가(시세 75% 기준, 만원)": st.column_config.NumberColumn(
                "추천 목표 낙찰가(75%)",
                help="평균 매매 시세 × 75% 기준 소액 경매 목표 낙찰가",
                format="%,.0f만원",
            ),
            "시세 대비 월세 수익률(%)": st.column_config.NumberColumn(
                "시세 대비 수익률",
                help="(평균 월세 × 12) ÷ (평균 매매 시세 - 평균 보증금) × 100",
                format="%.2f%%",
            ),
            "최근 1개월 증감률(%)": st.column_config.NumberColumn("최근 1개월 증감률", format="%+.1f%%"),
            "네이버 부동산": st.column_config.LinkColumn(
                "네이버 지도 (위치)",
                help="시/도 + 시/군/구 + 첫 번째 핵심 읍/면/동 위치가 바로 열리는 네이버 지도 링크",
                display_text="지도 보기 🔗",
            ),
        },
    )

    # 유망 지역을 관심 입찰 후보함에 원클릭 담기
    if not active_top20.empty:
        cand_options: List[str] = []
        cand_row_map: Dict[str, pd.Series] = {}
        for _, r in active_top20.iterrows():
            dong_txt = str(r.get("읍/면/동", "")).strip()
            region_full = (
                f"{r['시/도']} {r['시/군/구']} {dong_txt}"
                if dong_txt and dong_txt != "-"
                else f"{r['시/도']} {r['시/군/구']}"
            )
            lbl = (
                f"{int(r['순위'])}위 · {region_full} "
                f"({r['주력 유형']} · 월세 {float(r['평균 월세(만원)']):.1f}만 / 보증금 {int(r['평균 보증금(만원)']):,}만)"
            )
            cand_options.append(lbl)
            cand_row_map[lbl] = r

        c_sel, c_btn = st.columns([3.6, 1.4], vertical_alignment="bottom")
        with c_sel:
            chosen_top_label = st.selectbox(
                "⭐ 유망 지역을 후보함에 추가",
                options=cand_options,
                key="tab1_candidate_selector",
                help="선택한 유망 지역의 거래건수·보증금·월세·평균 매매시세·네이버 지도 링크를 3번 탭(내 입찰 후보 비교함)에 저장합니다.",
            )
        with c_btn:
            if st.button("⭐ 후보함 담기", key="tab1_add_candidate_btn", width="stretch"):
                row_sel = cand_row_map[chosen_top_label]
                dong_txt = str(row_sel.get("읍/면/동", "")).strip()
                region_full = (
                    f"{row_sel['시/도']} {row_sel['시/군/구']} {dong_txt}"
                    if dong_txt and dong_txt != "-"
                    else f"{row_sel['시/도']} {row_sel['시/군/구']}"
                )
                raw_sale = row_sel.get("평균 매매 시세(만원)")
                sale_val = (
                    round(float(raw_sale), 0)
                    if raw_sale is not None and not pd.isna(raw_sale) and float(raw_sale) > 0
                    else None
                )
                raw_bid = row_sel.get("추천 목표 낙찰가(시세 75% 기준, 만원)")
                bid_val = (
                    round(float(raw_bid), 0)
                    if raw_bid is not None and not pd.isna(raw_bid) and float(raw_bid) > 0
                    else None
                )
                raw_yield = row_sel.get("시세 대비 월세 수익률(%)")
                yield_str = (
                    f"{float(raw_yield):.2f}%"
                    if raw_yield is not None and not pd.isna(raw_yield)
                    else "-"
                )
                dep_val = int(row_sel["평균 보증금(만원)"])
                rent_val = round(float(row_sel["평균 월세(만원)"]), 1)

                add_candidate_item(
                    {
                        "출처": f"TOP 20 ({unit_short})",
                        "지역명": region_full,
                        "주택유형": str(row_sel["주력 유형"]),
                        "월세거래건수": int(row_sel["월세 거래건수"]),
                        "평균매매시세(만원)": sale_val,
                        "목표낙찰가(만원)": bid_val,
                        "실투자금(만원)": None,
                        "평균보증금(만원)": dep_val,
                        "평균월세(만원)": rent_val,
                        "월세/보증금": f"{rent_val:.1f}만 / {dep_val:,}만",
                        "세전월순수익(만원)": None,
                        "세후월순수익(만원)": None,
                        "연수익률(%)": yield_str,
                        "예상세후매도차익(만원)": None,
                        "메모": f"월세 활성도 {float(row_sel['월세 활성도 점수']):.1f}점 · 거래 {int(row_sel['월세 거래건수']):,}건",
                        "네이버지도": str(row_sel["네이버 부동산"]),
                    }
                )
                st.success(f"✅ **{region_full}**을(를) `📋 내 입찰 후보 비교함`에 담았습니다!")

    with st.expander("ℹ️ '월세 활성도 종합 점수' 산출 방식 보기"):
        st.markdown(
            f"""
            - **월세 총 거래건수 ({int(SCORE_WEIGHTS['volume'] * 100)}%):** 소액 조건을 충족하는 월세 계약 건수 (`log1p` 변환 후 0~100 정규화 — 공실 방어력)
            - **월세 비중 ({int(SCORE_WEIGHTS['ratio'] * 100)}%):** 동일 면적·유형 전체 전월세 거래 중 월세(`월세 > 0`) 비율
            - **평균 월세액 ({int(SCORE_WEIGHTS['rent'] * 100)}%):** 월세 현금흐름 수익성 (만원)
            - **최근 1개월 거래량 증감률 ({int(SCORE_WEIGHTS['growth'] * 100)}%):** 직전 월 대비 최근 월의 거래량 모멘텀 (-50% ~ +100% 클리핑)
            """
        )

    st.markdown("---")

    # --- E) 하단 ①: Plotly 인터랙티브 차트 ---
    st.subheader("📈 지역별 월세 거래량 및 평균 월세 단가 비교 차트")

    chart_tab_bar, chart_tab_scatter, chart_tab_type = st.tabs(
        [
            f"📊 {unit_short}별·유형별 월세 거래량 (막대)",
            "🎯 거래량 vs 평균 월세 단가 (산점도)",
            "🏘️ 부동산 유형별 조건 비교",
        ]
    )

    with chart_tab_bar:
        st.plotly_chart(
            build_volume_bar_chart(active_top20, selected_types, unit_short),
            width="stretch",
        )

    with chart_tab_scatter:
        st.plotly_chart(
            build_volume_vs_rent_scatter(active_top20, unit_short),
            width="stretch",
        )
        st.caption(
            "💡 **차트 해석 팁:** 점선 기준선 **우측 상단(1사분면)**에 위치한 지역일수록 "
            "월세 거래가 활발하면서(공실 위험 낮음) 평균 월세 단가도 높은(현금흐름 우수) 핵심 유망 지역입니다."
        )

    with chart_tab_type:
        col_t1, col_t2 = st.columns([3, 2])
        with col_t1:
            st.plotly_chart(build_type_comparison_chart(df_monthly), width="stretch")
        with col_t2:
            st.markdown("#### 📋 부동산 유형별 요약표")
            type_table = (
                df_monthly.groupby("부동산유형", as_index=False)
                .agg(
                    월세_거래건수=("월세", "size"),
                    평균_보증금_만원=("보증금", "mean"),
                    평균_월세_만원=("월세", "mean"),
                    평균_전용면적_sqm=("전용면적", "mean"),
                )
                .rename(
                    columns={
                        "부동산유형": "부동산 유형",
                        "월세_거래건수": "월세 거래건수",
                        "평균_보증금_만원": "평균 보증금(만원)",
                        "평균_월세_만원": "평균 월세(만원)",
                        "평균_전용면적_sqm": "평균 면적(㎡)",
                    }
                )
            )
            type_table["평균 보증금(만원)"] = type_table["평균 보증금(만원)"].round(0).astype(int)
            type_table["평균 월세(만원)"] = type_table["평균 월세(만원)"].round(1)
            type_table["평균 면적(㎡)"] = type_table["평균 면적(㎡)"].round(1)
            st.dataframe(type_table, width="stretch", hide_index=True)

    st.markdown("---")

    # --- F) 하단 ②: 엑셀(.xlsx) 원클릭 다운로드 ---
    st.subheader("📥 분석 리포트 엑셀(.xlsx) 다운로드")
    st.caption(
        "시·군·구 TOP 20, 읍·면·동 TOP 20, 전체 시·군·구 순위, 필터링된 개별 실거래 원본, 분석 조건 요약 "
        "총 5개 시트가 서식이 적용된 하나의 엑셀 파일로 다운로드됩니다."
    )

    filter_summary = {
        "생성 일시": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "분석 권역": active_region_label,
        "선택 시·군·구 수": f"{len(active_selected_codes)}개",
        "데이터 출처": "샘플 미리보기" if is_sample else "국토교통부 실거래가 OpenAPI (병렬 수집)",
        "조회 기간": f"{fetch_stats.get('start_ym', ym_list[0])} ~ {fetch_stats.get('end_ym', ym_list[-1])}",
        "선택 부동산 유형": selected_type_names,
        "전용면적 범위": f"{min_area:.0f}㎡ ~ {max_area:.0f}㎡",
        "보증금 상한선": f"{max_deposit:,}만 원 이하",
        "필터 통과 월세 거래건수": f"{len(df_monthly):,}건",
        "수집 소요 시간": f"{fetch_stats.get('elapsed_sec', 0)}초",
    }

    excel_bytes = export_analysis_to_excel(
        top_sigungu_df=top20_sigungu,
        all_sigungu_df=all_sigungu,
        all_dong_df=all_dong,
        df_monthly=df_monthly,
        filter_summary=filter_summary,
    )

    safe_tag = f"sample_{active_region_key}" if is_sample else active_region_key
    excel_filename = f"월세_유망지역_TOP20_{safe_tag}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"

    st.download_button(
        label="📊 엑셀(.xlsx) 파일 다운로드",
        data=excel_bytes,
        file_name=excel_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    return top20_sigungu


def render_tab2_auction_calculator(top20_sigungu_df: pd.DataFrame) -> None:
    """
    [탭 2] 경매 실투자금 & 경락잔금대출 수익률(ROI) 계산기 화면을 렌더링합니다.
    - 상단: 탭 1 유망 지역(시·군·구) 선택 시 평균 매매 시세·보증금·월세 자동 연동
    - 좌측(col_input): 목표 낙찰가율 슬라이더(60~85%) -> 낙찰가 자동 계산(직접 수정 가능),
                       대출비율(LTV), 금리, 상환방식, 보증금, 월세, 취득세, 부대비용
    - 우측(col_result): 핵심 지표 카드(최종 실투자금 · 예상 시세차익(안전마진) · 월 순수익 ·
                       월 대출이자 · 연 수익률), 자금 조달 구조 가로 누적 막대 차트, 금리 민감도 5행 표
    """
    st.subheader("🧮 경매 실투자금 & 경락잔금대출 수익률(ROI) 계산기")
    st.caption(
        "유망 지역의 **평균 매매 시세 × 목표 낙찰가율(60~85%)**로 적정 낙찰가를 자동 계산하고, "
        "**예상 시세차익(안전마진), 최종 실투자금, 월 순수익, 연 수익률(ROI)**을 즉시 시뮬레이션합니다."
    )

    # --- 1) 상단 데이터 연동: [탭 1] 조회된 유망 지역 평균 시세(매매·보증금·월세) 불러오기 ---
    if top20_sigungu_df is not None and not top20_sigungu_df.empty:
        market_options = ["(직접 입력)"]
        market_lookup = {}
        for _, row in top20_sigungu_df.iterrows():
            raw_sale = row.get("평균 매매 시세(만원)")
            has_sale = raw_sale is not None and not pd.isna(raw_sale) and float(raw_sale) > 0
            sale_val = float(raw_sale) if has_sale else None
            sale_str = f"매매 {format_krw_manwon(sale_val)}" if has_sale else "매매 거래 없음"
            dong_txt = str(row.get("읍/면/동", "")).strip()
            region_full = (
                f"{row['시/도']} {row['시/군/구']} {dong_txt}"
                if dong_txt and dong_txt != "-"
                else f"{row['시/도']} {row['시/군/구']}"
            )

            opt_label = (
                f"{int(row['순위'])}위 · {row['시/도']} {row['시/군/구']} "
                f"({sale_str} / 보증금 {int(row['평균 보증금(만원)']):,}만 / 월세 {float(row['평균 월세(만원)']):.1f}만)"
            )
            market_options.append(opt_label)
            market_lookup[opt_label] = {
                "sale_val": sale_val,
                "deposit": int(row["평균 보증금(만원)"]),
                "monthly_rent": round(float(row["평균 월세(만원)"]), 1),
                "region_name": region_full,
                "property_type": str(row.get("주력 유형", "")),
                "tx_count": int(row.get("월세 거래건수", 0)),
                "naver_map_url": str(row.get("네이버 부동산", "")),
            }

        # 탭 1 권역 변경 등으로 기존 선택값이 목록에서 사라진 경우 안전 초기화
        if st.session_state.get("calc_region_selector") not in market_options:
            st.session_state["calc_region_selector"] = "(직접 입력)"
            st.session_state["calc_linked_meta"] = None

        def _on_select_market_region() -> None:
            chosen = st.session_state.get("calc_region_selector", "(직접 입력)")
            if chosen in market_lookup:
                meta = market_lookup[chosen]
                avg_sale = meta["sale_val"]
                st.session_state["calc_deposit"] = int(meta["deposit"])
                st.session_state["calc_monthly_rent"] = float(meta["monthly_rent"])
                st.session_state["calc_market_price"] = avg_sale
                st.session_state["calc_linked_meta"] = meta
                st.session_state["calc_candidate_region_name"] = str(meta["region_name"])
                # 매매 시세가 있으면 (평균 매매 시세 × 목표 낙찰가율) 자동 세팅, 없으면 기본 12,000만 원 유지
                ratio = float(st.session_state.get("calc_target_bid_ratio", 75))
                new_bid = compute_target_winning_bid(
                    market_price=avg_sale,
                    target_bid_ratio=ratio,
                    default_bid=12000,
                )
                st.session_state["calc_winning_bid"] = new_bid
                # 세후 시뮬레이터 예상 매도가 기본값도 연동 시세(또는 낙찰가 × 1.15)로 자동 동기화
                st.session_state["calc_expected_sale_price"] = (
                    int(round(avg_sale))
                    if avg_sale is not None and avg_sale > 0
                    else int(round(new_bid * 1.15 / 10.0) * 10)
                )
            else:
                st.session_state["calc_market_price"] = None
                st.session_state["calc_linked_meta"] = None
                st.session_state["calc_candidate_region_name"] = ""

        st.selectbox(
            "📍 조회된 유망 지역 평균 시세 불러오기 (선택 시 매매 시세·목표 낙찰가·보증금·월세 자동 반영)",
            options=market_options,
            key="calc_region_selector",
            on_change=_on_select_market_region,
            help="[탭 1] TOP 20 지역의 평균 매매 시세(75% 목표 낙찰가), 보증금, 월세를 계산기에 자동 입력합니다.",
        )
    else:
        st.info(
            "💡 **[탭 1: 권역별 월세 유망 지역 TOP 20]**에서 데이터를 조회(또는 샘플 미리보기)하시면, "
            "유망 지역의 **평균 매매 시세 · 보증금 · 월세**를 이곳에서 원클릭으로 불러올 수 있습니다."
        )

    st.markdown("---")

    # --- 2) 좌/우 2단 레이아웃 (입력 패널 : 결과 시각화 = 1 : 1.3) ---
    col_input, col_result = st.columns([1, 1.3], gap="large")

    current_market_price = st.session_state.get("calc_market_price")
    has_active_market = (
        current_market_price is not None
        and not pd.isna(current_market_price)
        and float(current_market_price) > 0
    )

    with col_input:
        st.markdown("#### 📝 투자 조건 입력")

        # (0) 최상단: 목표 낙찰가율(%) 슬라이더 (60% ~ 85%, 기본 75%)
        # 지역 시세가 연동되어 있으면 슬라이더 조절 시 경매 낙찰가가 즉시 자동 재계산됨
        def _on_change_target_bid_ratio() -> None:
            m_price = st.session_state.get("calc_market_price")
            if m_price is not None and not pd.isna(m_price) and float(m_price) > 0:
                ratio = float(st.session_state.get("calc_target_bid_ratio", 75))
                st.session_state["calc_winning_bid"] = compute_target_winning_bid(
                    market_price=float(m_price),
                    target_bid_ratio=ratio,
                    default_bid=12000,
                )

        target_bid_ratio = st.slider(
            "🎯 목표 낙찰가율 (%)",
            min_value=60,
            max_value=85,
            step=1,
            key="calc_target_bid_ratio",
            on_change=_on_change_target_bid_ratio,
            help="평균 매매 시세 대비 목표 경매 낙찰가 비율입니다. 슬라이더 조절 시 아래 낙찰가가 자동 계산됩니다.",
        )

        if has_active_market:
            st.caption(
                f"📌 연동 평균 매매 시세: **{format_krw_manwon(float(current_market_price))}** "
                f"× {target_bid_ratio}% = **{format_krw_manwon(float(current_market_price) * target_bid_ratio / 100)}**"
            )
        else:
            st.caption("📌 시세 미연동 상태 (상단에서 유망 지역을 선택하면 시세 × 목표 낙찰가율로 자동 계산됩니다)")

        # (1) 경매 낙찰가 (만원, 기본 1억 2천만 원 — 자동 계산되되 직접 수정도 가능)
        winning_bid = st.number_input(
            "🔨 경매 낙찰가 (만 원) — 직접 수정 가능",
            min_value=1000,
            max_value=200000,
            step=100,
            key="calc_winning_bid",
            help="지역 선택 및 목표 낙찰가율에 따라 자동 입력되며, 원하시는 금액을 직접 수정할 수도 있습니다.",
        )
        st.caption(f"적용 낙찰가: **{format_krw_manwon(winning_bid)}**")

        # (2) 경락잔금대출 비율 (50% ~ 85%, 기본 75%, 70~80% 핵심 구간 강조)
        ltv_ratio = st.slider(
            "🏦 경락잔금대출 비율 (LTV %)",
            min_value=50,
            max_value=85,
            value=75,
            step=1,
            help="일반적으로 소액 경매 경락잔금대출은 낙찰가의 70~80% 구간에서 많이 활용됩니다.",
        )
        if 70 <= ltv_ratio <= 80:
            st.caption(f"✅ **경락잔금대출 일반 활용 구간 (70~80%)** · 대출 원금: **{format_krw_manwon(winning_bid * ltv_ratio / 100)}**")
        else:
            st.caption(f"대출 원금: **{format_krw_manwon(winning_bid * ltv_ratio / 100)}** *(일반 경락잔금대출 구간: 70~80%)*")

        # (3) 대출 연이율 (2.5% ~ 8.0%, 0.1% 단위, 기본 4.5%)
        interest_rate = st.slider(
            "📈 대출 연이율 (%)",
            min_value=2.5,
            max_value=8.0,
            value=4.5,
            step=0.1,
            format="%.1f%%",
        )

        # (4) 상환 방식 옵션 (기본: 만기일시상환 이자 기준 / 원리금균등 선택 가능)
        repayment_method = st.radio(
            "💳 대출 상환 방식",
            options=REPAYMENT_OPTIONS,
            index=0,
            horizontal=True,
        )
        loan_years = 30
        if repayment_method == REPAYMENT_EQUAL_INSTALLMENT:
            loan_years = st.slider(
                "⏳ 원리금균등 대출 기간 (년)",
                min_value=5,
                max_value=40,
                value=30,
                step=5,
            )

        # (5) 예상 임차 보증금 & 월세 (상단 지역 시세 불러오기와 session_state 자동 연동)
        sub_c1, sub_c2 = st.columns(2)
        with sub_c1:
            deposit = st.number_input(
                "🔐 예상 임차 보증금 (만 원)",
                min_value=0,
                max_value=50000,
                step=100,
                key="calc_deposit",
            )
        with sub_c2:
            monthly_rent = st.number_input(
                "💵 예상 월세 (만 원)",
                min_value=0.0,
                max_value=1000.0,
                step=1.0,
                format="%.1f",
                key="calc_monthly_rent",
            )

        # (6) 취득세율 선택 라디오 버튼
        tax_type = st.radio(
            "🧾 취득세율 유형",
            options=list(TAX_RATE_OPTIONS.keys()),
            index=0,
            help="주택 수, 부동산 유형(오피스텔 4.6%), 법인 여부(8.4%)에 따라 취득세율이 달라집니다.",
        )

        # (7) 부대비용 (명도비·수리비·법무사 등, 기본 300만 원)
        extra_cost = st.number_input(
            "🛠️ 부대비용 — 명도비·수리비·법무사 등 (만 원)",
            min_value=0,
            max_value=10000,
            value=300,
            step=50,
        )

    # --- 3) 핵심 수익률 및 안전마진 계산 ---
    calc = calculate_auction_roi(
        winning_bid=winning_bid,
        ltv_ratio=ltv_ratio,
        interest_rate=interest_rate,
        deposit=deposit,
        monthly_rent=monthly_rent,
        tax_type=tax_type,
        extra_cost=extra_cost,
        repayment_method=repayment_method,
        loan_years=loan_years,
        market_price=current_market_price,
    )

    with col_result:
        st.markdown("#### 📊 수익성 및 안전마진 분석 결과")

        # 적자(월 순수익 < 0) 경고 박스
        if calc["is_deficit"]:
            st.error(
                "⚠️ **주의: 월 대출이자가 월세보다 많아 매월 현금 유출이 발생합니다.** "
                f"(매월 {abs(calc['monthly_net_income']):.1f}만 원 적자 · 낙찰가 하향 또는 보증금/월세 조건 재검토 권장)"
            )

        # 무피/플러스피(실투자금 <= 0) 안내 배지
        if calc["is_no_cash"]:
            if calc["actual_investment"] < 0:
                st.success(
                    f"🎉 **플러스피 투자 구간!** 대출금과 임차인 보증금이 총 소요 자금보다 "
                    f"**{format_krw_manwon(calc['plus_p_amount'])}** 더 많아 초기 현금 유입이 발생합니다."
                )
            else:
                st.success("🎉 **무피 투자 구간!** 실투자금 0원으로 초기 자기자본 부담이 없습니다.")

        # (1) 핵심 지표 카드 (상단 2열: 실투자금 · 안전마진 / 하단 3열: 월 순수익 · 월 대출이자 · 연 수익률)
        k_top1, k_top2 = st.columns(2)
        with k_top1:
            inv_delta = (
                f"플러스피 +{calc['plus_p_amount']:,.0f}만 원"
                if calc["actual_investment"] < 0
                else f"총 소요자금 대비 자기자본 {calc['equity_ratio']:.1f}%"
            )
            st.metric(
                label="💰 최종 실투자금",
                value=format_krw_manwon(calc["actual_investment"]),
                delta=inv_delta,
                delta_color="normal" if calc["actual_investment"] <= 0 else "off",
            )
        with k_top2:
            if calc["safety_margin"] is not None:
                sm_val = float(calc["safety_margin"])
                disc_pct = float(calc["discount_rate_pct"])
                sm_sign = "+" if sm_val > 0 else ""
                sm_delta = (
                    f"시세 대비 {disc_pct:.1f}% 할인 (평균 시세 {format_krw_manwon(calc['market_price'])})"
                    if sm_val >= 0
                    else f"시세 대비 {abs(disc_pct):.1f}% 고가 낙찰 주의!"
                )
                st.metric(
                    label="🛡️ 예상 시세차익 (안전마진)",
                    value=f"{sm_sign}{format_krw_manwon(sm_val)}",
                    delta=sm_delta,
                    delta_color="normal" if sm_val >= 0 else "inverse",
                )
            else:
                st.metric(
                    label="🛡️ 예상 시세차익 (안전마진)",
                    value="시세 미연동",
                    delta="상단에서 유망 지역 선택 시 자동 계산",
                    delta_color="off",
                )

        k_bot1, k_bot2, k_bot3 = st.columns(3)
        with k_bot1:
            st.metric(
                label="💵 월 순수익 (월세-이자)",
                value=f"{calc['monthly_net_income']:+.1f}만 원",
                delta=f"연 {calc['annual_net_income']:+,.1f}만 원",
                delta_color="normal" if calc["monthly_net_income"] >= 0 else "inverse",
            )
        with k_bot2:
            is_equal = repayment_method == REPAYMENT_EQUAL_INSTALLMENT
            loan_card_label = "🏦 월 원리금 상환액" if is_equal else "🏦 월 대출이자"
            loan_card_delta = (
                f"원금 {calc['monthly_principal']:.1f}만 + 이자 {calc['monthly_interest']:.1f}만"
                if is_equal
                else f"대출 {calc['loan_amount']:,.0f}만 · {interest_rate:.1f}%"
            )
            st.metric(
                label=loan_card_label,
                value=f"{calc['monthly_payment']:.1f}만 원",
                delta=loan_card_delta,
                delta_color="off",
            )
        with k_bot3:
            roi_delta = (
                "실투자금 0원 이하"
                if calc["is_no_cash"]
                else ("수익률 우수" if (calc["roi_percent"] or 0) >= 8.0 else "보수적 구간")
            )
            st.metric(
                label="🚀 연 수익률 (ROI)",
                value=str(calc["roi_display"]),
                delta=roi_delta,
                delta_color="normal" if (calc["is_no_cash"] or (calc["roi_percent"] or 0) >= 0) else "inverse",
            )

        # (2) 자금 조달 구조 시각화 (Plotly 가로 누적 막대 차트)
        funding_df = build_funding_structure(calc)
        funding_fig = build_funding_bar_chart(funding_df, float(calc["total_cost"]))
        st.plotly_chart(funding_fig, width="stretch")

        # 자금 상세 산출 내역 (초보자 이해용)
        with st.expander("🧾 총 소요 자금 및 실투자금 상세 산출 내역", expanded=False):
            breakdown_rows = [
                {"항목": "① 경매 낙찰가", "금액(만원)": f"{calc['winning_bid']:,.1f}", "비고": format_krw_manwon(calc["winning_bid"])},
                {"항목": f"② 취득세 ({calc['tax_rate_pct']}%)", "금액(만원)": f"+{calc['acquisition_tax']:,.1f}", "비고": tax_type},
                {"항목": "③ 부대비용 (명도·수리·법무사)", "금액(만원)": f"+{calc['extra_cost']:,.1f}", "비고": "입력 비용"},
                {"항목": "= 총 소요 자금 (①+②+③)", "금액(만원)": f"{calc['total_cost']:,.1f}", "비고": format_krw_manwon(calc["total_cost"])},
                {"항목": f"④ 경락잔금대출 ({ltv_ratio}%)", "금액(만원)": f"-{calc['loan_amount']:,.1f}", "비고": format_krw_manwon(calc["loan_amount"])},
                {"항목": "⑤ 예상 임차인 보증금", "금액(만원)": f"-{calc['deposit']:,.1f}", "비고": format_krw_manwon(calc["deposit"])},
                {"항목": "= 최종 실투자금 (총소요-④-⑤)", "금액(만원)": f"{calc['actual_investment']:,.1f}", "비고": "음수(-)면 플러스피"},
            ]
            if calc["market_price"] is not None:
                breakdown_rows.append(
                    {
                        "항목": "★ 예상 시세차익 (평균시세-낙찰가)",
                        "금액(만원)": f"{calc['safety_margin']:+,.1f}",
                        "비고": f"평균 시세 {format_krw_manwon(calc['market_price'])} 기준",
                    }
                )
            st.dataframe(pd.DataFrame(breakdown_rows), width="stretch", hide_index=True)

        # (3) 금리 변동 민감도 미니 표 (5행: -1.0%, -0.5%, 현재, +0.5%, +1.0%)
        st.markdown("##### 📉 금리 변동 민감도 분석 (±0.5%p / ±1.0%p)")
        sens_df = build_interest_sensitivity_table(
            winning_bid=winning_bid,
            ltv_ratio=ltv_ratio,
            base_interest_rate=interest_rate,
            deposit=deposit,
            monthly_rent=monthly_rent,
            tax_type=tax_type,
            extra_cost=extra_cost,
            repayment_method=repayment_method,
            loan_years=loan_years,
        )
        st.dataframe(sens_df, width="stretch", hide_index=True)

        # (4) 하단 필수 안내 문구
        st.caption(
            "※ 실제 경락잔금대출 한도는 감정가·낙찰가·KB시세 및 개인 DSR/LTV 규제에 따라 달라질 수 있습니다."
        )

    # --- 4) 세후 실질 수익률 & 보유·임대·양도세 시뮬레이터 (접이식 패널) ---
    st.markdown("---")
    default_sale_anchor = (
        int(round(float(current_market_price)))
        if has_active_market
        else int(round(float(winning_bid) * 1.15 / 10.0) * 10)
    )
    sale_anchor_sig = (int(winning_bid), round(float(current_market_price), 1) if has_active_market else None)
    if st.session_state.get("calc_sale_anchor_sig") != sale_anchor_sig:
        st.session_state["calc_expected_sale_price"] = max(1000, default_sale_anchor)
        st.session_state["calc_sale_anchor_sig"] = sale_anchor_sig

    with st.expander("🧾 세후 실질 수익률 & 보유·양도세 시뮬레이터", expanded=True):
        t_col1, t_col2, t_col3 = st.columns(3, gap="medium")

        with t_col1:
            housing_tax_status = st.radio(
                "🏠 주택 수 / 과세 유형",
                options=HOUSING_TAX_STATUS_OPTIONS,
                index=1,
                key="tax_housing_status",
                help="1주택(공시가격 12억 이하 추정)은 월세·2년 이상 보유 양도세 비과세 요건을 검토합니다.",
            )

        with t_col2:
            rental_tax_method = st.radio(
                "💼 임대소득세 과세 방식",
                options=RENTAL_TAX_METHOD_OPTIONS,
                index=0,
                key="tax_rental_method",
            )
            sep_expense_rate = 0.50
            sep_basic_deduction = 200.0
            comp_tax_rate_pct = 15.0

            if rental_tax_method == RENTAL_TAX_SEPARATE:
                sep_opt = st.selectbox(
                    "필요경비율 · 기본공제 선택",
                    options=list(SEPARATE_EXPENSE_OPTIONS.keys()),
                    index=0,
                    key="tax_separate_option",
                )
                sep_expense_rate = SEPARATE_EXPENSE_OPTIONS[sep_opt]["expense_rate"]
                sep_basic_deduction = SEPARATE_EXPENSE_OPTIONS[sep_opt]["basic_deduction"]
            else:
                comp_tax_rate_pct = float(
                    st.slider(
                        "종합소득세 한계세율 (%)",
                        min_value=6,
                        max_value=45,
                        value=15,
                        step=1,
                        key="tax_comp_rate",
                        help="타 근로·사업소득과 합산 적용되는 예상 한계세율 구간을 선택하세요.",
                    )
                )

        with t_col3:
            expected_sale_price = st.number_input(
                "🏷️ 예상 매도가 (만 원)",
                min_value=1000,
                max_value=300000,
                step=100,
                key="calc_expected_sale_price",
                help="기본값은 연동된 평균 매매 시세 또는 목표 낙찰가 × 1.15입니다.",
            )
            st.caption(f"적용 매도가: **{format_krw_manwon(expected_sale_price)}**")
            holding_period = st.selectbox(
                "📆 예상 보유 기간 (양도세율)",
                options=HOLDING_PERIOD_OPTIONS,
                index=2,
                key="tax_holding_period",
            )

        tax_sim = calculate_after_tax_simulation(
            calc_result=calc,
            housing_tax_status=housing_tax_status,
            rental_tax_method=rental_tax_method,
            expense_rate=sep_expense_rate,
            basic_deduction=sep_basic_deduction,
            comprehensive_tax_rate_pct=comp_tax_rate_pct,
            expected_sale_price=expected_sale_price,
            holding_period=holding_period,
        )

        if tax_sim["separate_limit_exceeded"]:
            st.warning(
                f"⚠️ 연간 월세 합계({tax_sim['annual_rent']:,.0f}만 원)가 분리과세 한도(2,000만 원)를 초과하므로 "
                "실제 신고 시 **종합과세** 대상이 될 수 있습니다."
            )

        st.markdown("##### 📊 세후 실질 수익성 & 매도 차익 요약")
        tm1, tm2, tm3, tm4 = st.columns(4)
        with tm1:
            st.metric(
                label="💵 세후 월 순수익",
                value=f"{tax_sim['after_tax_monthly_net']:+.1f}만 원",
                delta=f"세전 대비 -{tax_sim['monthly_total_tax']:.2f}만 원 (세금 차감)",
                delta_color="normal" if tax_sim["after_tax_monthly_net"] >= 0 else "inverse",
            )
        with tm2:
            st.metric(
                label="🚀 세후 연 수익률 (ROI)",
                value=str(tax_sim["after_tax_roi_display"]),
                delta=f"세후 연 {tax_sim['after_tax_annual_net']:+,.1f}만 원",
                delta_color="normal"
                if (calc["is_no_cash"] or (tax_sim["after_tax_roi_percent"] or 0) >= 0)
                else "inverse",
            )
        with tm3:
            st.metric(
                label="🏛️ 월 환산 보유·임대세",
                value=f"{tax_sim['monthly_total_tax']:.2f}만 원",
                delta=(
                    f"재산세 연 {tax_sim['annual_property_tax']:.1f}만 · "
                    f"임대세 연 {tax_sim['annual_rental_tax']:.1f}만"
                ),
                delta_color="off",
            )
        with tm4:
            st.metric(
                label="💎 매도 시 예상 세후 순차익",
                value=format_krw_manwon(float(tax_sim["after_tax_sale_gain"])),
                delta=(
                    f"세전 {tax_sim['gross_sale_gain']:+,.0f}만 - "
                    f"양도세 {tax_sim['capital_gains_tax']:,.1f}만"
                ),
                delta_color="normal" if float(tax_sim["after_tax_sale_gain"]) >= 0 else "inverse",
            )

        st.caption(
            f"📌 추정 공시가격(낙찰가 60%): **{format_krw_manwon(float(tax_sim['official_price']))}** · "
            f"{tax_sim['rental_tax_note']} · 양도세 기준: {tax_sim['applied_cgt_label']}"
        )
        st.caption(
            "※ 본 세금 계산은 의사결정 참고용 간이 추정치이며, 실제 세액은 공시가격·등록임대 여부·타 소득 합산에 따라 달라집니다."
        )

    # --- 5) 현재 시뮬레이션 조건을 관심 입찰 후보함에 저장 ---
    st.markdown("##### 📌 관심 입찰 후보함에 현재 시뮬레이션 저장")
    linked_meta = st.session_state.get("calc_linked_meta") or {}

    s_col1, s_col2, s_col3 = st.columns([1.4, 2.2, 1.4], vertical_alignment="bottom")
    with s_col1:
        custom_region_input = st.text_input(
            "📍 후보 지역명 / 물건명",
            placeholder="예: 서울특별시 관악구 남현동",
            key="calc_candidate_region_name",
            help="상단에서 유망 지역을 불러온 경우 자동 입력되며 직접 수정할 수 있습니다.",
        )
    with s_col2:
        candidate_memo = st.text_input(
            "📝 한 줄 입찰 메모",
            placeholder="예: 사당역 도보 5분, 2회 유찰 시 입찰",
            key="calc_candidate_memo",
        )
    with s_col3:
        if st.button(
            "📌 현재 시뮬레이션 조건을 입찰 후보함에 저장",
            type="primary",
            key="tab2_save_candidate_btn",
            width="stretch",
        ):
            save_region_name = (custom_region_input or "").strip() or "직접 입력 물건"
            save_prop_type = str(linked_meta.get("property_type") or tax_type)
            save_tx_count = linked_meta.get("tx_count")
            save_map_url = str(linked_meta.get("naver_map_url") or "").strip()
            if not save_map_url and save_region_name != "직접 입력 물건":
                save_map_url = build_naver_land_url(sido=save_region_name)

            add_candidate_item(
                {
                    "출처": "경매 수익률 계산기",
                    "지역명": save_region_name,
                    "주택유형": save_prop_type,
                    "월세거래건수": save_tx_count,
                    "평균매매시세(만원)": round(float(current_market_price), 0) if has_active_market else None,
                    "목표낙찰가(만원)": round(float(calc["winning_bid"]), 0),
                    "실투자금(만원)": round(float(calc["actual_investment"]), 1),
                    "평균보증금(만원)": round(float(calc["deposit"]), 0),
                    "평균월세(만원)": round(float(calc["monthly_rent"]), 1),
                    "월세/보증금": f"{float(calc['monthly_rent']):.1f}만 / {int(round(float(calc['deposit']))):,}만",
                    "세전월순수익(만원)": round(float(calc["monthly_net_income"]), 1),
                    "세후월순수익(만원)": round(float(tax_sim["after_tax_monthly_net"]), 1),
                    "연수익률(%)": str(tax_sim["after_tax_roi_display"]),
                    "예상세후매도차익(만원)": round(float(tax_sim["after_tax_sale_gain"]), 1),
                    "메모": (candidate_memo or "").strip() or f"LTV {ltv_ratio}% · 금리 {interest_rate:.1f}% · {housing_tax_status}",
                    "네이버지도": save_map_url,
                }
            )
            st.success(f"✅ **{save_region_name}** 시뮬레이션 조건을 `📋 내 입찰 후보 비교함`에 저장했습니다!")


def render_tab3_candidate_box() -> None:
    """
    [탭 3] 관심 입찰 후보군 비교함 화면을 렌더링합니다.
    - 1번 탭(유망 지역 TOP 20) 및 2번 탭(경매 수익률 계산기)에서 저장한 후보들을
      한눈에 비교하고, 개별 삭제 · 전체 초기화 · 엑셀(.xlsx) 다운로드를 제공합니다.
    """
    st.subheader("📋 내 입찰 후보 비교함")
    st.caption(
        "유망 지역 TOP 20과 경매 수익률·세후 시뮬레이션에서 담은 관심 물건들을 나란히 비교합니다. "
        "(후보 목록은 `./cache/saved_candidates.json`에 자동 저장되어 앱 재시작 후에도 유지됩니다.)"
    )

    candidates: List[Dict[str, object]] = list(st.session_state.get("saved_candidates") or [])

    if not candidates:
        st.info(
            "📭 아직 저장된 입찰 후보가 없습니다.\n\n"
            "- **1번 탭 (`📊 권역별 월세 유망 지역 TOP 20`)**: 표 하단의 **`⭐ 후보함 담기`** 버튼으로 관심 지역을 담아보세요.\n"
            "- **2번 탭 (`🧮 경매 실투자금 & 수익률 계산기`)**: 수익률·세후 시뮬레이션 후 **`📌 현재 시뮬레이션 조건을 입찰 후보함에 저장`** 버튼으로 조건과 메모를 저장해 보세요."
        )
        return

    cand_df = pd.DataFrame(candidates)
    expected_cols = [
        "id",
        "저장일시",
        "출처",
        "지역명",
        "주택유형",
        "목표낙찰가(만원)",
        "실투자금(만원)",
        "월세/보증금",
        "세전월순수익(만원)",
        "세후월순수익(만원)",
        "연수익률(%)",
        "예상세후매도차익(만원)",
        "메모",
        "네이버지도",
    ]
    for col in expected_cols:
        if col not in cand_df.columns:
            cand_df[col] = None

    # 상단 요약 KPI 카드 (4열)
    valid_after_net = pd.to_numeric(cand_df["세후월순수익(만원)"], errors="coerce").dropna()
    valid_actual_inv = pd.to_numeric(cand_df["실투자금(만원)"], errors="coerce").dropna()
    valid_rent = pd.to_numeric(cand_df.get("평균월세(만원)"), errors="coerce").dropna()

    c_m1, c_m2, c_m3, c_m4 = st.columns(4)
    with c_m1:
        st.metric("📌 저장된 입찰 후보", f"{len(cand_df)}건")
    with c_m2:
        best_net_str = f"{float(valid_after_net.max()):+.1f}만 원" if not valid_after_net.empty else "-"
        st.metric("🏆 최고 세후 월 순수익", best_net_str)
    with c_m3:
        min_inv_str = format_krw_manwon(float(valid_actual_inv.min())) if not valid_actual_inv.empty else "-"
        st.metric("💰 최저 실투자금", min_inv_str)
    with c_m4:
        avg_rent_str = f"{float(valid_rent.mean()):.1f}만 원" if not valid_rent.empty else "-"
        st.metric("💵 후보 평균 월세", avg_rent_str)

    st.markdown("---")

    display_cols = [
        "지역명",
        "주택유형",
        "목표낙찰가(만원)",
        "실투자금(만원)",
        "월세/보증금",
        "세후월순수익(만원)",
        "연수익률(%)",
        "예상세후매도차익(만원)",
        "메모",
        "네이버지도",
        "출처",
        "저장일시",
    ]

    st.dataframe(
        cand_df[display_cols],
        width="stretch",
        hide_index=True,
        height=min(520, 80 + len(cand_df) * 38),
        column_config={
            "지역명": st.column_config.TextColumn("지역명", width="medium"),
            "주택유형": st.column_config.TextColumn("주택유형", width="medium"),
            "목표낙찰가(만원)": st.column_config.NumberColumn("목표낙찰가", format="%,.0f만원"),
            "실투자금(만원)": st.column_config.NumberColumn("실투자금", format="%,.1f만원"),
            "월세/보증금": st.column_config.TextColumn("월세 / 보증금", width="medium"),
            "세후월순수익(만원)": st.column_config.NumberColumn("세후 월 순수익", format="%+.1f만원"),
            "연수익률(%)": st.column_config.TextColumn("연 수익률 (ROI)", width="small"),
            "예상세후매도차익(만원)": st.column_config.NumberColumn("세후 매도차익", format="%+,.0f만원"),
            "메모": st.column_config.TextColumn("메모", width="large"),
            "네이버지도": st.column_config.LinkColumn(
                "네이버 지도",
                help="해당 입찰 후보 지역의 네이버 지도 위치 바로가기",
                display_text="지도 보기 🔗",
            ),
            "출처": st.column_config.TextColumn("저장 출처", width="small"),
            "저장일시": st.column_config.TextColumn("저장일시", width="small"),
        },
    )

    st.markdown("---")

    # 개별 삭제 · 전체 초기화 · 엑셀 다운로드 컨트롤 바
    mgmt_col1, mgmt_col2, mgmt_col3, mgmt_col4 = st.columns([2.6, 1.1, 1.1, 1.8], vertical_alignment="bottom")

    del_options: List[str] = []
    del_id_map: Dict[str, str] = {}
    for idx, c in enumerate(candidates, start=1):
        cid = str(c.get("id", idx))
        label = f"#{idx} · {c.get('지역명', '-')} ({c.get('주택유형', '-')} · {c.get('저장일시', '')})"
        del_options.append(label)
        del_id_map[label] = cid

    with mgmt_col1:
        chosen_del = st.selectbox(
            "🗑️ 삭제할 후보 선택",
            options=del_options,
            key="tab3_delete_selector",
        )
    with mgmt_col2:
        if st.button("🗑️ 선택 삭제", key="tab3_delete_one_btn", width="stretch"):
            remove_candidate_item(del_id_map[chosen_del])
            st.rerun()
    with mgmt_col3:
        if st.button("🧹 전체 초기화", key="tab3_clear_all_btn", width="stretch"):
            clear_all_candidates()
            st.rerun()
    with mgmt_col4:
        cand_excel_bytes = export_candidates_to_excel(candidates)
        cand_filename = f"내_입찰후보_비교표_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        st.download_button(
            label="📥 입찰 후보 비교표 엑셀(.xlsx) 다운로드",
            data=cand_excel_bytes,
            file_name=cand_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
        )


# ====================================================================
# 7. 각 탭 실행 및 탭 1 -> 탭 2 -> 탭 3 데이터 연동
# ====================================================================

with tab1:
    top20_sigungu_for_calc = render_tab1_monthly_ranking(
        active_selected_codes=selected_codes,
        active_region_key=region_key,
        active_region_display=region_display_label,
    )

with tab2:
    render_tab2_auction_calculator(top20_sigungu_for_calc)

with tab3:
    render_tab3_candidate_box()



