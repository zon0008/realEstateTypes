"""
calculator.py
====================================================================
소액 부동산 경매 실투자금 · 경락잔금대출 이자 · 수익률(ROI) 계산 엔진 모듈

주요 기능:
1. 경매 낙찰가, 경락잔금대출 비율(LTV), 대출 금리, 취득세 유형, 부대비용,
   예상 보증금·월세를 기반으로 실투자금·월 순수익·연 수익률(ROI)을 계산합니다.
2. 만기일시상환(이자만 납부, 기본값)과 원리금균등상환(원금+이자) 방식을 모두 지원합니다.
3. 실투자금이 0원 이하(무피/플러스피 투자)일 때 ZeroDivisionError를 방지하고
   "무피 투자 (∞%)"로 안전하게 표시합니다.
4. 현재 금리 기준 -1.0%p ~ +1.0%p(0.5%p 간격) 5단계 금리 변동 민감도 표를 생성합니다.
5. 자금 조달 구조(경락잔금대출 · 임차인 보증금 · 내 실투자금) 시각화용 데이터를 제공합니다.
"""

from __future__ import annotations

from typing import Dict, List, Optional

import pandas as pd


# ====================================================================
# 1. 세율 및 상환 방식 상수 정의
# ====================================================================

# 취득세율 옵션 (지방교육세·농어촌특별세 포함 실질 표준세율 기준)
TAX_RATE_OPTIONS: Dict[str, float] = {
    "일반 주택 (1.1%)": 0.011,
    "오피스텔·다주택 (4.6%)": 0.046,
    "법인·중과 (8.4%)": 0.084,
}

# 대출 상환 방식 옵션
REPAYMENT_INTEREST_ONLY = "만기일시상환 (이자만 납부)"
REPAYMENT_EQUAL_INSTALLMENT = "원리금균등상환 (원금+이자)"
REPAYMENT_OPTIONS: List[str] = [
    REPAYMENT_INTEREST_ONLY,
    REPAYMENT_EQUAL_INSTALLMENT,
]


# ====================================================================
# 2. 금액 포맷팅 및 월 상환액 계산 유틸리티
# ====================================================================

def format_krw_manwon(amount_manwon: float) -> str:
    """
    만원 단위 숫자를 한국 부동산에서 읽기 쉬운 'X억 X,XXX만 원' 형식으로 변환합니다.
    예: 12000 -> '1억 2,000만 원', -350 -> '-350만 원', 850 -> '850만 원'
    """
    sign = "-" if amount_manwon < 0 else ""
    abs_val = abs(amount_manwon)
    eok = int(abs_val // 10000)
    man = abs_val % 10000

    # 정수에 가까우면 소수점 생략, 소수점이 의미 있으면 첫째 자리까지 표시
    man_str = f"{man:,.0f}" if abs(man - round(man)) < 0.05 else f"{man:,.1f}"

    if eok > 0:
        if man < 0.05:
            return f"{sign}{eok:,}억 원"
        return f"{sign}{eok:,}억 {man_str}만 원"
    return f"{sign}{man_str}만 원"


def compute_monthly_loan_cost(
    loan_amount: float,
    annual_interest_rate: float,
    repayment_method: str = REPAYMENT_INTEREST_ONLY,
    loan_years: int = 30,
) -> Dict[str, float]:
    """
    대출 원금과 연이율, 상환 방식에 따른 매월 대출 비용(만원)을 계산합니다.

    - 만기일시상환 (기본): 월 대출이자 = (대출 원금 × 연이율) / 12
    - 원리금균등상환: 매월 동일한 원금+이자 상환액 = P * r*(1+r)^n / ((1+r)^n - 1)
    """
    if loan_amount <= 0:
        return {
            "monthly_payment": 0.0,
            "monthly_interest": 0.0,
            "monthly_principal": 0.0,
        }

    monthly_rate = max(0.0, float(annual_interest_rate)) / 100.0 / 12.0

    # 1) 만기일시상환: 매달 이자만 납부
    if repayment_method == REPAYMENT_INTEREST_ONLY:
        monthly_interest = loan_amount * monthly_rate
        return {
            "monthly_payment": round(monthly_interest, 2),
            "monthly_interest": round(monthly_interest, 2),
            "monthly_principal": 0.0,
        }

    # 2) 원리금균등상환: 매달 원금 + 이자 균등 납부
    total_months = max(1, int(loan_years) * 12)
    if monthly_rate == 0:
        monthly_payment = loan_amount / total_months
        first_interest = 0.0
    else:
        factor = (1.0 + monthly_rate) ** total_months
        monthly_payment = loan_amount * (monthly_rate * factor) / (factor - 1.0)
        first_interest = loan_amount * monthly_rate

    first_principal = max(0.0, monthly_payment - first_interest)
    return {
        "monthly_payment": round(monthly_payment, 2),
        "monthly_interest": round(first_interest, 2),
        "monthly_principal": round(first_principal, 2),
    }


# ====================================================================
# 3. 핵심 경매 실투자금 & 수익률(ROI) 계산 엔진
# ====================================================================

def compute_target_winning_bid(
    market_price: Optional[float],
    target_bid_ratio: float = 75.0,
    default_bid: int = 12000,
) -> int:
    """
    지역 평균 매매 시세와 목표 낙찰가율(%)로 적정 경매 목표 낙찰가(만원)를 계산합니다.
    평균 매매 시세가 없거나(None/NaN/0 이하) 거래가 없는 지역이면 기본 낙찰가(12,000만원)를 유지합니다.
    """
    if market_price is None or pd.isna(market_price) or float(market_price) <= 0:
        return int(default_bid)
    calculated = float(market_price) * (float(target_bid_ratio) / 100.0)
    # 10만원 단위로 깔끔하게 반올림 (최소 1,000만원 하한)
    return max(1000, int(round(calculated / 10.0) * 10))


def calculate_auction_roi(
    winning_bid: float = 12000.0,
    ltv_ratio: float = 75.0,
    interest_rate: float = 4.5,
    deposit: float = 1000.0,
    monthly_rent: float = 65.0,
    tax_type: str = "일반 주택 (1.1%)",
    extra_cost: float = 300.0,
    repayment_method: str = REPAYMENT_INTEREST_ONLY,
    loan_years: int = 30,
    market_price: Optional[float] = None,
) -> Dict[str, object]:
    """
    경매 낙찰 조건을 입력받아 실투자금, 월 대출이자, 월 순수익, 연 수익률(ROI),
    그리고 시세 대비 예상 시세차익(안전마진)을 산출합니다.

    [핵심 산출 공식]
    - 대출 원금           = 낙찰가 × (ltv_ratio / 100)
    - 취득세              = 낙찰가 × 취득세율
    - 총 소요 자금        = 낙찰가 + 취득세 + 부대비용
    - 실투자금            = 총 소요 자금 - 대출 원금 - 예상 임차 보증금
                            (0원 미만일 경우 마이너스 금액 그대로 표시해 플러스피 확인 가능)
    - 월 대출이자         = (대출 원금 × 연이율) / 12  (원리금균등 선택 시 월 원리금 상환액 반영)
    - 월 순수익           = 예상 월세 - 월 대출비용
    - 연 순수익           = 월 순수익 × 12
    - 연 수익률(ROI)      = (연 순수익 / 실투자금) × 100
                            (실투자금 <= 0일 경우 ZeroDivisionError 방지 -> "무피 투자 (∞%)")
    - 예상 시세차익(안전마진) = 평균 매매 시세 - 나의 낙찰가
    """
    # 1) 대출 원금 및 취득세 계산
    loan_amount = round(float(winning_bid) * (float(ltv_ratio) / 100.0), 1)
    tax_rate = TAX_RATE_OPTIONS.get(tax_type, 0.011)
    acquisition_tax = round(float(winning_bid) * tax_rate, 1)

    # 2) 총 소요 자금 및 최종 실투자금 계산 (마이너스 허용 -> 플러스피 판별 가능)
    total_cost = round(float(winning_bid) + acquisition_tax + float(extra_cost), 1)
    actual_investment = round(total_cost - loan_amount - float(deposit), 1)

    # 3) 월 대출비용(이자 또는 원리금) 및 월/연 순수익 계산
    loan_cost = compute_monthly_loan_cost(
        loan_amount=loan_amount,
        annual_interest_rate=interest_rate,
        repayment_method=repayment_method,
        loan_years=loan_years,
    )
    monthly_payment = loan_cost["monthly_payment"]
    monthly_interest = loan_cost["monthly_interest"]
    monthly_principal = loan_cost["monthly_principal"]

    monthly_net_income = round(float(monthly_rent) - monthly_payment, 2)
    annual_net_income = round(monthly_net_income * 12.0, 1)

    # 4) 실투자금 대비 연 수익률(ROI %) 계산 — 분모 0 이하 예외 처리
    if actual_investment <= 0:
        is_no_cash = True
        roi_percent: Optional[float] = None
        roi_display = "무피 투자 (∞%)"
    else:
        is_no_cash = False
        roi_percent = round((annual_net_income / actual_investment) * 100.0, 2)
        roi_display = f"{roi_percent:.2f}%"

    # 5) 자기자본 비율 (총 소요 자금 대비 내 실투자금 비중)
    equity_ratio = (
        round((max(0.0, actual_investment) / total_cost) * 100.0, 1)
        if total_cost > 0
        else 0.0
    )

    # 6) 안전마진(예상 시세차익) 계산: 평균 매매 시세가 유효할 때만 산출
    has_market_price = (
        market_price is not None
        and not pd.isna(market_price)
        and float(market_price) > 0
    )
    if has_market_price:
        valid_market = round(float(market_price), 1)
        safety_margin: Optional[float] = round(valid_market - float(winning_bid), 1)
        discount_rate_pct: Optional[float] = round((safety_margin / valid_market) * 100.0, 1)
        bid_to_market_pct: Optional[float] = round((float(winning_bid) / valid_market) * 100.0, 1)
    else:
        valid_market = None
        safety_margin = None
        discount_rate_pct = None
        bid_to_market_pct = None

    return {
        "winning_bid": round(float(winning_bid), 1),
        "ltv_ratio": float(ltv_ratio),
        "interest_rate": float(interest_rate),
        "deposit": round(float(deposit), 1),
        "monthly_rent": round(float(monthly_rent), 1),
        "tax_type": tax_type,
        "tax_rate_pct": round(tax_rate * 100.0, 2),
        "extra_cost": round(float(extra_cost), 1),
        "repayment_method": repayment_method,
        "loan_years": int(loan_years),
        "loan_amount": loan_amount,
        "acquisition_tax": acquisition_tax,
        "total_cost": total_cost,
        "actual_investment": actual_investment,
        "plus_p_amount": round(abs(actual_investment), 1) if actual_investment < 0 else 0.0,
        "equity_ratio": equity_ratio,
        "monthly_payment": monthly_payment,
        "monthly_interest": monthly_interest,
        "monthly_principal": monthly_principal,
        "monthly_net_income": monthly_net_income,
        "annual_net_income": annual_net_income,
        "is_no_cash": is_no_cash,
        "is_deficit": monthly_net_income < 0,
        "roi_percent": roi_percent,
        "roi_display": roi_display,
        "market_price": valid_market,
        "safety_margin": safety_margin,
        "discount_rate_pct": discount_rate_pct,
        "bid_to_market_pct": bid_to_market_pct,
    }


# ====================================================================
# 4. 자금 조달 구조 시각화 데이터 및 금리 변동 민감도 표 생성
# ====================================================================

def build_funding_structure(calc_result: Dict[str, object]) -> pd.DataFrame:
    """
    총 소요 자금 중 경락잔금대출 · 임차인 보증금 · 내 실투자금의 비중(%)을 계산하여
    Plotly 가로 누적 막대 차트용 DataFrame을 반환합니다.

    - 실투자금이 음수(플러스피)인 경우 내 실투자금은 0원으로 표시하고,
      대출+보증금이 총 소요 자금을 초과하는 구조로 비중을 정규화해 표시합니다.
    """
    total_cost = float(calc_result["total_cost"])
    loan_amt = max(0.0, float(calc_result["loan_amount"]))
    deposit_amt = max(0.0, float(calc_result["deposit"]))
    equity_amt = max(0.0, float(calc_result["actual_investment"]))

    # 전체 조달 합계 (무피/플러스피 시 총 소요자금보다 클 수 있음)
    denom = max(total_cost, loan_amt + deposit_amt + equity_amt, 1.0)

    items = [
        {
            "항목": "경락잔금대출",
            "금액(만원)": round(loan_amt, 1),
            "비중(%)": round((loan_amt / denom) * 100.0, 1),
            "색상": "#2563EB",
        },
        {
            "항목": "임차인 보증금",
            "금액(만원)": round(deposit_amt, 1),
            "비중(%)": round((deposit_amt / denom) * 100.0, 1),
            "색상": "#10B981",
        },
        {
            "항목": "내 실투자금",
            "금액(만원)": round(equity_amt, 1),
            "비중(%)": round((equity_amt / denom) * 100.0, 1),
            "색상": "#F59E0B",
        },
    ]
    return pd.DataFrame(items)


def build_interest_sensitivity_table(
    winning_bid: float,
    ltv_ratio: float,
    base_interest_rate: float,
    deposit: float,
    monthly_rent: float,
    tax_type: str,
    extra_cost: float,
    repayment_method: str = REPAYMENT_INTEREST_ONLY,
    loan_years: int = 30,
) -> pd.DataFrame:
    """
    현재 금리 기준 -1.0%p, -0.5%p, 현재 금리, +0.5%p, +1.0%p 5가지 시나리오별
    월 대출이자(또는 상환액), 월 순수익, 연 수익률(ROI) 변화를 비교하는 5행 표를 생성합니다.
    """
    deltas = [
        (-1.0, "-1.0%p (금리 하락)"),
        (-0.5, "-0.5%p (금리 소폭 하락)"),
        (0.0, "▶ 현재 금리"),
        (+0.5, "+0.5%p (금리 소폭 상승)"),
        (+1.0, "+1.0%p (금리 상승)"),
    ]

    is_equal = repayment_method == REPAYMENT_EQUAL_INSTALLMENT
    payment_col_name = "월 원리금 상환액(만원)" if is_equal else "월 대출이자(만원)"

    rows: List[Dict[str, object]] = []
    for delta, label in deltas:
        # 금리가 0.1% 미만으로 내려가지 않도록 하한 안전 처리
        sim_rate = round(max(0.1, float(base_interest_rate) + delta), 2)
        res = calculate_auction_roi(
            winning_bid=winning_bid,
            ltv_ratio=ltv_ratio,
            interest_rate=sim_rate,
            deposit=deposit,
            monthly_rent=monthly_rent,
            tax_type=tax_type,
            extra_cost=extra_cost,
            repayment_method=repayment_method,
            loan_years=loan_years,
        )

        status_badge = "🔴 적자(현금유출)" if res["is_deficit"] else "🟢 흑자"
        rows.append(
            {
                "금리 시나리오": label,
                "적용 금리(%)": f"{sim_rate:.1f}%",
                payment_col_name: round(float(res["monthly_payment"]), 1),
                "월 순수익(만원)": round(float(res["monthly_net_income"]), 1),
                "연 수익률(ROI)": str(res["roi_display"]),
                "현금흐름 상태": status_badge,
            }
        )

    return pd.DataFrame(rows)
