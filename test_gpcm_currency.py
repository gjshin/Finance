"""주가 통화와 재무제표 통화가 다른 회사의 시가총액·부채비율 회귀 테스트. 네트워크를 쓰지 않는다.

런던 상장사는 야후가 주가를 펜스(GBp)로 주고 재무제표는 달러로 주는 경우가 있다. 예전에는 두 값을
그대로 나눠 부채비율이 몇십 배 작게 나왔다. yfinance 만 가짜로 바꾸고 수집 → WACC → 엑셀은 진짜를 태운다.

    python test_gpcm_currency.py
"""
import io
import logging
import os
import sys

logging.disable(logging.WARNING)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import numpy as np
import openpyxl
import pandas as pd

import GPCM as M

BASE = '2025-12-31'
DAYS = pd.bdate_range('2015-12-01', BASE)
LAST_PX = DAYS[-1]                              # 마지막 주가 날짜(시험에서 바꾼다)
SHARES, DEBT, PX = 1e9, 6e9, 200.0
# 티커: (주가 통화, 재무제표 통화)
CUR = {'PUSD.L': ('GBp', 'USD'), 'PGBP.L': ('GBp', 'GBP'), 'SAME': ('USD', 'USD'), 'NOFIN': ('USD', None),
       'ADR': ('USD', 'JPY'), 'NOFX': ('GBp', 'CHF')}
FX = {'GBPUSD=X': 1.25, 'JPYUSD=X': 0.008}     # USDJPY 는 없고 뒤집은 쌍만 있다


class FakeTicker:
    def __init__(self, t):
        self.t = t
        d = [pd.Timestamp(BASE), pd.Timestamp('2024-12-31')]
        self.income_stmt = pd.DataFrame({c: {'Total Revenue': 5e9, 'Operating Income': 6e8, 'EBIT': 6e8, 'EBITDA': 8e8,
                                             'Pretax Income': 5e8, 'Net Income Common Stockholders': 4e8} for c in d})
        self.balance_sheet = pd.DataFrame({c: {'Long Term Debt And Capital Lease Obligation': DEBT, 'Stockholders Equity': 1e9,
                                               'Ordinary Shares Number': SHARES} for c in d})
        self.quarterly_income_stmt = self.quarterly_balance_sheet = pd.DataFrame()

    @property
    def info(self):
        px, fin = CUR[self.t]
        i = {'longName': self.t, 'currency': px, 'country': 'United Kingdom'}
        return dict(i, financialCurrency=fin) if fin else i

    def history(self, **k):
        if self.t.endswith('=X'):
            if self.t not in FX:
                return pd.DataFrame()
            # 주가가 없는 기준일 뒤 날짜에는 다른 환율을 둔다 — 주가 날짜의 환율을 써야 한다
            fx = pd.Series(FX[self.t], index=DAYS)
            fx.iloc[-1] = 9.9 if LAST_PX < DAYS[-1] else fx.iloc[-1]
            return pd.DataFrame({'Close': fx})
        w = 1 + 0.02 * np.sin(np.arange(len(DAYS)) / 7.0)
        w[-2:] = 1.0
        return pd.DataFrame({'Close': PX * w}, index=DAYS).loc[:LAST_PX]


M.yf.Ticker = FakeTicker
M.yf.download = lambda *a, **k: pd.DataFrame({'Close': 100 * (1 + 0.02 * np.sin(np.arange(len(DAYS)) / 7.0))}, index=DAYS)
M.get_kpmg_tax_rates = lambda: {'United Kingdom': 0.25}


def bundle(t):
    f = getattr(M.fetch_ticker_bundle, '__wrapped__', M.fetch_ticker_bundle)
    return f(t, BASE, 2, True, False)


def expect_cap(t, cur, px):
    b = bundle(t)
    assert b['ok'], b['error']
    g = b['periods']['Y']
    assert g['Currency'] == cur, g['Currency']
    assert abs(g['Market_Cap_M'] - px * SHARES / 1e6) < 0.01, g['Market_Cap_M']
    assert abs(g['IBD'] - DEBT / 1e6) < 0.01, g['IBD']
    assert abs(g['DE_Ratio'] - g['IBD'] * 1e6 / (px * SHARES)) < 1e-9, g['DE_Ratio']
    return b


def flags(b, level):
    return [f['Message'] for f in b['flags'] if f['Item'] == '통화' and f['Level'] == level]


def pence_vs_dollar():
    b = expect_cap('PUSD.L', 'USD', 2.5)               # 200펜스 = 2파운드 = 2.5달러
    assert flags(b, M.SEV_WARN), '환산 안내 없음'
    m = b['market_rows'][0]
    assert (m['Quote_Close'], m['Quote_Currency'], m['FX']) == (200.0, 'GBp', 0.0125), m
    return '시가총액 2,500백만 달러'


def pence_vs_pound():
    assert flags(expect_cap('PGBP.L', 'GBP', 2.0), M.SEV_INFO)
    return '시가총액 2,000백만 파운드'


def same_currency():
    b = expect_cap('SAME', 'USD', 200.0)
    assert not [f for f in b['flags'] if f['Item'] == '통화']
    return '환산 없음'


def inverse_pair():
    expect_cap('ADR', 'JPY', 25000.0)                 # 200 / 0.008
    return '뒤집은 환율 사용'


def missing_fin_currency():
    assert flags(expect_cap('NOFIN', 'USD', 200.0), M.SEV_WARN)
    return '확인 필요 표시'


def beta_not_converted():
    b = bundle('PUSD.L')
    assert abs(b['price_series'].iloc[-1] - 200.0) < 1e-9, '베타용 주가까지 환산됨'
    return '베타는 상장 통화 그대로'


def fx_on_price_date():
    global LAST_PX
    LAST_PX = DAYS[-2]
    try:
        expect_cap('PUSD.L', 'USD', 2.5)
    finally:
        LAST_PX = DAYS[-1]
    return '주가 날짜의 환율 사용'


def fx_failure_and_book():
    """환율을 못 받은 회사는 평균에서 빠지고, 엑셀의 시가총액 열이 환산값을 쓴다."""
    p = [{'label': 'Y-1', 'year': 2024, 'qtr': '4Q'}, {'label': 'Y', 'year': 2025, 'qtr': '4Q'}]
    r = M.get_gpcm_data(['PUSD.L', 'NOFX'], ['2024-12-31', BASE], user_rf_rate=.04, force_annual=True)
    all_p, bs, pl, mk, pa, pr = r[:6]
    assert list(all_p['Y']) == ['PUSD.L'], list(all_p['Y'])
    wacc = next(x for x in r if isinstance(x, dict) and 'Target_WACC' in x)
    dv = all_p['Y']['PUSD.L']['Debt_Ratio']
    assert abs(wacc['Avg_Debt_Ratio'] - dv) < 1e-12, wacc['Avg_Debt_Ratio']
    out = M.create_excel(all_p, bs, pl, mk, pa, pr, BASE, ['2024-12-31', BASE], {'PUSD.L': 'P'}, wacc,
                         data_quality_rows=[], target_inputs={}, daily_price_span='off')
    ws = openpyxl.load_workbook(io.BytesIO(out.getvalue() if hasattr(out, 'getvalue') else out))['Market_Cap']
    h = {c.value: c.column for c in ws[4]}
    v = {k: ws.cell(5, c).value for k, c in h.items()}
    assert h['Equity Value (M)'] == 11, '기존 열 위치가 바뀜(GPCM 시트 참조가 어긋난다)'
    assert v['Curr'] == 'USD' and v['Close Price'] == 2.5 and v['Quote Curr'] == 'GBp' and v['Mkt Cap (M)'] == 2500, v
    return '제외·엑셀 확인'


CASES = [(f.__name__, f) for f in (pence_vs_dollar, pence_vs_pound, same_currency, inverse_pair, missing_fin_currency,
                                   beta_not_converted, fx_on_price_date, fx_failure_and_book)]

if __name__ == '__main__':
    fails = 0
    for name, fn in CASES:
        try:
            print(f'{name:<24}통과    {fn()}')
        except Exception as exc:  # noqa: BLE001
            fails += 1
            print(f'{name:<24}실패    {type(exc).__name__}: {exc}')
    print('\n전부 통과' if not fails else f'\n{fails}건 실패')
    sys.exit(1 if fails else 0)
