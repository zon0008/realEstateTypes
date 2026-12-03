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

from io import BytesIO
from typing import Dict, List, Optional

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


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

# 세후 시뮬레이터 — 주택 수 / 과세 유형 옵션
HOUSING_SINGLE = "1주택 (비과세 요건 검토)"
HOUSING_MULTI = "다주택 (일반과세)"
HOUSING_OFFICETEL = "오피스텔 (업무용·일반임대)"
HOUSING_TAX_STATUS_OPTIONS: List[str] = [
    HOUSING_SINGLE,
    HOUSING_MULTI,
    HOUSING_OFFICETEL,
]

# 세후 시뮬레이터 — 임대소득세 과세 방식 옵션
RENTAL_TAX_SEPARATE = "분리과세 (연 2,000만 원 이하 · 15.4%)"
RENTAL_TAX_COMPREHENSIVE = "종합과세 (타 소득 합산 한계세율)"
RENTAL_TAX_METHOD_OPTIONS: List[str] = [
    RENTAL_TAX_SEPARATE,
    RENTAL_TAX_COMPREHENSIVE,
]

# 분리과세 필요경비율 / 기본공제 옵션
SEPARATE_EXPENSE_OPTIONS: Dict[str, Dict[str, float]] = {
    "미등록 임대 (필요경비 50% · 기본공제 200만 원)": {
        "expense_rate": 0.50,
        "basic_deduction": 200.0,
    },
    "등록 임대 (필요경비 60% · 기본공제 400만 원)": {
        "expense_rate": 0.60,
        "basic_deduction": 400.0,
    },
}

# 세후 시뮬레이터 — 보유 기간별 양도소득세율 옵션
HOLDING_UNDER_1Y = "1년 미만 (단기 양도세율 70%)"
HOLDING_1Y_TO_2Y = "1년 이상 ~ 2년 미만 (60%)"
HOLDING_2Y_PLUS = "2년 이상 보유 (기본세율 6~45% 누진공제)"
HOLDING_PERIOD_OPTIONS: List[str] = [
    HOLDING_UNDER_1Y,
    HOLDING_1Y_TO_2Y,
    HOLDING_2Y_PLUS,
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


# ====================================================================
# 5. 세후 실질 수익률 · 보유세 · 임대소득세 · 양도소득세 시뮬레이터 엔진
# ====================================================================

def estimate_annual_property_tax(
    winning_bid: float,
    housing_tax_status: str = HOUSING_MULTI,
) -> Dict[str, float]:
    """
    목표 낙찰가의 약 60%를 공시가격으로 가정하여 연간 예상 보유세(재산세 간이 추정) 및
    월 환산액을 산출합니다. (단위: 만 원)

    - 주택(1주택/다주택): 공시가격 × 60%(공정시장가액비율) 기준 0.1%~0.4% 누진 구간 적용
    - 오피스텔(업무용·일반임대): 공시가격 × 70% 기준 건축물 표준세율 0.25% 적용
    - 지방교육세(재산세의 20%) 포함 간이 추정치 반환
    """
    official_price = max(0.0, float(winning_bid) * 0.60)

    if housing_tax_status == HOUSING_OFFICETEL:
        tax_base = official_price * 0.70
        base_tax = tax_base * 0.0025
    else:
        tax_base = official_price * 0.60
        if tax_base <= 6000.0:
            base_tax = tax_base * 0.001
        elif tax_base <= 15000.0:
            base_tax = 6.0 + (tax_base - 6000.0) * 0.0015
        elif tax_base <= 30000.0:
            base_tax = 19.5 + (tax_base - 15000.0) * 0.0025
        else:
            base_tax = 57.0 + (tax_base - 30000.0) * 0.004

    # 지방교육세(재산세 본세의 20%) 포함
    annual_property_tax = round(base_tax * 1.20, 2)
    monthly_property_tax = round(annual_property_tax / 12.0, 2)
    return {
        "official_price": round(official_price, 1),
        "property_tax_base": round(tax_base, 1),
        "annual_property_tax": annual_property_tax,
        "monthly_property_tax": monthly_property_tax,
    }


def estimate_annual_rental_income_tax(
    monthly_rent: float,
    housing_tax_status: str = HOUSING_MULTI,
    rental_tax_method: str = RENTAL_TAX_SEPARATE,
    expense_rate: float = 0.50,
    basic_deduction: float = 200.0,
    comprehensive_tax_rate_pct: float = 15.0,
    official_price: float = 0.0,
) -> Dict[str, object]:
    """
    연간 월세 합계에 대한 예상 임대소득세(연간·월 환산)를 산출합니다. (단위: 만 원)

    - 1주택 (비과세 요건 검토): 추정 공시가격 12억 원 이하일 경우 월세 비과세(0원) 적용
    - 분리과세: max(0, 연간 월세 × (1 - 필요경비율) - 기본공제) × 15.4%
    - 종합과세: 연간 월세 × 0.5 × 선택 한계세율(%)
    """
    annual_rent = max(0.0, float(monthly_rent) * 12.0)

    if annual_rent <= 0:
        return {
            "annual_rent": 0.0,
            "rental_tax_base": 0.0,
            "annual_rental_tax": 0.0,
            "monthly_rental_tax": 0.0,
            "is_exempt_rental": False,
            "separate_limit_exceeded": False,
            "rental_tax_note": "월세 수입 없음",
        }

    # 1주택 기준시가 12억 원 이하 월세 임대소득 비과세 검토
    if housing_tax_status == HOUSING_SINGLE and official_price <= 120000.0:
        return {
            "annual_rent": round(annual_rent, 1),
            "rental_tax_base": 0.0,
            "annual_rental_tax": 0.0,
            "monthly_rental_tax": 0.0,
            "is_exempt_rental": True,
            "separate_limit_exceeded": False,
            "rental_tax_note": "1주택(공시가격 12억 이하 추정) 월세 임대소득 비과세 적용",
        }

    separate_limit_exceeded = (
        rental_tax_method == RENTAL_TAX_SEPARATE and annual_rent > 2000.0
    )

    if rental_tax_method == RENTAL_TAX_SEPARATE:
        tax_base = max(0.0, annual_rent * (1.0 - float(expense_rate)) - float(basic_deduction))
        annual_tax = round(tax_base * 0.154, 2)
        note = (
            f"분리과세 적용 (필요경비 {int(expense_rate * 100)}% · 기본공제 {int(basic_deduction):,}만 원 · 세율 15.4%)"
        )
    else:
        rate = max(0.0, float(comprehensive_tax_rate_pct)) / 100.0
        tax_base = annual_rent * 0.50
        annual_tax = round(tax_base * rate, 2)
        note = f"종합과세 적용 (필요경비 50% 가정 · 한계세율 {comprehensive_tax_rate_pct:.0f}%)"

    return {
        "annual_rent": round(annual_rent, 1),
        "rental_tax_base": round(tax_base, 1),
        "annual_rental_tax": annual_tax,
        "monthly_rental_tax": round(annual_tax / 12.0, 2),
        "is_exempt_rental": False,
        "separate_limit_exceeded": separate_limit_exceeded,
        "rental_tax_note": note,
    }


def _compute_progressive_income_tax(tax_base_manwon: float) -> float:
    """대한민국 현행 소득세법 기본세율(6%~45%) 누진공제표로 산출세액(만원)을 계산합니다."""
    tb = max(0.0, float(tax_base_manwon))
    if tb <= 1400.0:
        return tb * 0.06
    if tb <= 5000.0:
        return tb * 0.15 - 126.0
    if tb <= 8800.0:
        return tb * 0.24 - 576.0
    if tb <= 15000.0:
        return tb * 0.35 - 1544.0
    if tb <= 30000.0:
        return tb * 0.38 - 1994.0
    if tb <= 50000.0:
        return tb * 0.40 - 2594.0
    if tb <= 100000.0:
        return tb * 0.42 - 3594.0
    return tb * 0.45 - 6594.0


def estimate_capital_gains_tax(
    expected_sale_price: float,
    winning_bid: float,
    acquisition_tax: float,
    extra_cost: float,
    holding_period: str = HOLDING_2Y_PLUS,
    housing_tax_status: str = HOUSING_MULTI,
) -> Dict[str, object]:
    """
    매도 시 예상 양도차익, 양도소득세(지방소득세 10% 포함) 및 최종 세후 순차익을 계산합니다.
    (단위: 만 원)

    - 세전 매도 차익 = 예상 매도가 - 목표 낙찰가 - 취득세 - 부대비용
    - 1주택 + 2년 이상 보유 + 매도가 12억 원 이하: 1세대 1주택 비과세(0원) 검토 적용
    - 1년 미만: 단기 양도세율 70% (지방소득세 포함 77%)
    - 1년~2년 미만: 단기 양도세율 60% (지방소득세 포함 66%)
    - 2년 이상 보유: 양도소득 기본공제 250만 원 차감 후 기본세율(6~45% 누진공제) × 1.1
    """
    gross_gain = round(
        float(expected_sale_price)
        - float(winning_bid)
        - float(acquisition_tax)
        - float(extra_cost),
        1,
    )

    if gross_gain <= 0:
        return {
            "expected_sale_price": round(float(expected_sale_price), 1),
            "gross_sale_gain": gross_gain,
            "capital_gains_tax": 0.0,
            "after_tax_sale_gain": gross_gain,
            "is_exempt_cgt": False,
            "applied_cgt_label": "양도차익 없음 (과세 제외)",
        }

    # 1세대 1주택 2년 이상 보유 & 12억 이하 비과세 요건 검토
    if (
        housing_tax_status == HOUSING_SINGLE
        and holding_period == HOLDING_2Y_PLUS
        and float(expected_sale_price) <= 120000.0
    ):
        return {
            "expected_sale_price": round(float(expected_sale_price), 1),
            "gross_sale_gain": gross_gain,
            "capital_gains_tax": 0.0,
            "after_tax_sale_gain": gross_gain,
            "is_exempt_cgt": True,
            "applied_cgt_label": "1주택 2년 이상 보유(12억 이하) 비과세 적용",
        }

    if holding_period == HOLDING_UNDER_1Y:
        cgt = round(gross_gain * 0.70 * 1.10, 1)
        label = "단기 양도세율 70% + 지방소득세 7% (합계 77%)"
    elif holding_period == HOLDING_1Y_TO_2Y:
        cgt = round(gross_gain * 0.60 * 1.10, 1)
        label = "단기 양도세율 60% + 지방소득세 6% (합계 66%)"
    else:
        tax_base = max(0.0, gross_gain - 250.0)
        base_tax = _compute_progressive_income_tax(tax_base)
        cgt = round(base_tax * 1.10, 1)
        label = "기본세율(6~45% 누진공제, 기본공제 250만 원) + 지방소득세 10%"

    after_tax_gain = round(gross_gain - cgt, 1)
    return {
        "expected_sale_price": round(float(expected_sale_price), 1),
        "gross_sale_gain": gross_gain,
        "capital_gains_tax": cgt,
        "after_tax_sale_gain": after_tax_gain,
        "is_exempt_cgt": False,
        "applied_cgt_label": label,
    }


def calculate_after_tax_simulation(
    calc_result: Dict[str, object],
    housing_tax_status: str = HOUSING_MULTI,
    rental_tax_method: str = RENTAL_TAX_SEPARATE,
    expense_rate: float = 0.50,
    basic_deduction: float = 200.0,
    comprehensive_tax_rate_pct: float = 15.0,
    expected_sale_price: Optional[float] = None,
    holding_period: str = HOLDING_2Y_PLUS,
) -> Dict[str, object]:
    """
    기존 세전 수익률 계산 결과(`calc_result`)에 보유세(재산세), 임대소득세, 양도소득세를
    반영하여 세후 실질 월 순수익, 세후 연 수익률(ROI), 매도 시 세후 순차익을 통합 산출합니다.
    """
    winning_bid = float(calc_result["winning_bid"])
    monthly_rent = float(calc_result["monthly_rent"])
    acquisition_tax = float(calc_result["acquisition_tax"])
    extra_cost = float(calc_result["extra_cost"])
    actual_investment = float(calc_result["actual_investment"])
    pre_tax_monthly_net = float(calc_result["monthly_net_income"])

    if expected_sale_price is None or float(expected_sale_price) <= 0:
        market_p = calc_result.get("market_price")
        if market_p is not None and not pd.isna(market_p) and float(market_p) > 0:
            expected_sale_price = float(market_p)
        else:
            expected_sale_price = round(winning_bid * 1.15, 0)

    prop_res = estimate_annual_property_tax(
        winning_bid=winning_bid,
        housing_tax_status=housing_tax_status,
    )
    rental_res = estimate_annual_rental_income_tax(
        monthly_rent=monthly_rent,
        housing_tax_status=housing_tax_status,
        rental_tax_method=rental_tax_method,
        expense_rate=expense_rate,
        basic_deduction=basic_deduction,
        comprehensive_tax_rate_pct=comprehensive_tax_rate_pct,
        official_price=prop_res["official_price"],
    )
    cgt_res = estimate_capital_gains_tax(
        expected_sale_price=float(expected_sale_price),
        winning_bid=winning_bid,
        acquisition_tax=acquisition_tax,
        extra_cost=extra_cost,
        holding_period=holding_period,
        housing_tax_status=housing_tax_status,
    )

    monthly_total_tax = round(
        float(prop_res["monthly_property_tax"]) + float(rental_res["monthly_rental_tax"]),
        2,
    )
    annual_total_tax = round(
        float(prop_res["annual_property_tax"]) + float(rental_res["annual_rental_tax"]),
        2,
    )

    after_tax_monthly_net = round(pre_tax_monthly_net - monthly_total_tax, 2)
    after_tax_annual_net = round(after_tax_monthly_net * 12.0, 1)

    if actual_investment <= 0:
        after_tax_roi_percent: Optional[float] = None
        after_tax_roi_display = "무피 투자 (∞%)"
    else:
        after_tax_roi_percent = round((after_tax_annual_net / actual_investment) * 100.0, 2)
        after_tax_roi_display = f"{after_tax_roi_percent:.2f}%"

    return {
        **prop_res,
        **rental_res,
        **cgt_res,
        "monthly_total_tax": monthly_total_tax,
        "annual_total_tax": annual_total_tax,
        "pre_tax_monthly_net": pre_tax_monthly_net,
        "after_tax_monthly_net": after_tax_monthly_net,
        "after_tax_annual_net": after_tax_annual_net,
        "after_tax_roi_percent": after_tax_roi_percent,
        "after_tax_roi_display": after_tax_roi_display,
        "housing_tax_status": housing_tax_status,
        "rental_tax_method": rental_tax_method,
        "holding_period": holding_period,
    }


# ====================================================================
# 6. 관심 입찰 후보군 비교표 엑셀(.xlsx) 내보내기 (openpyxl 스타일링)
# ====================================================================

def export_candidates_to_excel(candidates: List[Dict[str, object]]) -> bytes:
    """
    저장된 관심 입찰 후보 목록(`saved_candidates`)을 서식이 적용된
    엑셀(.xlsx) 바이너리 데이터로 변환합니다.
    """
    export_cols = [
        "저장일시",
        "출처",
        "지역명",
        "주택유형",
        "월세거래건수",
        "평균매매시세(만원)",
        "목표낙찰가(만원)",
        "실투자금(만원)",
        "평균보증금(만원)",
        "평균월세(만원)",
        "월세/보증금",
        "세전월순수익(만원)",
        "세후월순수익(만원)",
        "연수익률(%)",
        "예상세후매도차익(만원)",
        "메모",
        "네이버지도",
    ]
    df = pd.DataFrame(candidates) if candidates else pd.DataFrame(columns=export_cols)
    for col in export_cols:
        if col not in df.columns:
            df[col] = ""
    df = df[export_cols]

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="관심_입찰후보_비교표", index=False)
        ws = writer.sheets["관심_입찰후보_비교표"]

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

    output.seek(0)
    return output.getvalue()

