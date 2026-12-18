# -*- coding: utf-8 -*-
"""
기법별 주식 모의매매 엔진 (실제 주문·계좌 연결 없음, 투자 조언 아님)

실행 모드 (--mode):
  auto   : 현재 한국시간에 맞춰 자동 선택 (작업 스케줄러가 이 모드로 호출)
  prep   : 일봉 갱신 + 기법별 스크리닝 (장 시작 전)
  trade  : 장중 시세 확인 -> 손절/목표가 매도 -> 빈 자리 매수 (30분마다)
  eod    : 장 마감 후 종가 기준 청산 규칙 + 일봉 갱신 + 다음날 후보 스크리닝
  report : 엑셀만 다시 생성

data/*.pkl 은 이 스크립트가 직접 만든 로컬 캐시만 읽습니다(외부 파일 아님).
"""
import os, sys, json, pickle, argparse, datetime as dt, time, traceback, math
from concurrent.futures import ThreadPoolExecutor
import numpy as np
import pandas as pd
import requests

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
OUT_DIR = os.path.dirname(BASE)
XLSX = os.path.join(os.environ.get("XLSX_DIR", OUT_DIR), "기법별_모의매매_추적.xlsx")   # GitHub Actions에서는 저장소 루트
STATE = os.path.join(DATA, "state.json")
LOG = os.path.join(DATA, "run_log.txt")
os.makedirs(DATA, exist_ok=True)
KST = dt.timezone(dt.timedelta(hours=9))

# ----------------------------------------------------------------- 설정
CAPITAL = 10_000_000          # 기법별 자본금 (사용자 지정)
PER_STOCK = 1_000_000         # 종목당 매수 금액 (사용자 지정)
SLOTS = 10                    # 항상 유지할 종목 수 (사용자 지정)
COMMISSION = 0.00015          # 매수·매도 수수료 0.015% [추정: 온라인 증권사 일반 수준]
SELL_TAX = 0.0020             # 2026년 증권거래세 0.20% (코스피 0.05%+농특세 0.15%, 코스닥 0.20%)
MIN_AMOUNT20 = 10e8           # 20일 평균 거래대금 10억원 이상만
COOLDOWN_DAYS = 5             # 매도한 종목은 5일간 같은 기법에서 재매수 금지
EXPERIMENT_DAYS = 31          # 실험 기간(일). 시작일+31일 이후에는 신규 매수 중단, 평가만 계속

TECHS = [
    dict(key="MINERVINI", tab="미너비니 VCP", name="마크 미너비니 SEPA·VCP (추세 템플릿)",
         grade="A", grade_note="미국 투자 챔피언십 2021 +334.8% 우승 (주최측 공식 발표)"),
    dict(key="ONEIL", tab="오닐 CANSLIM", name="윌리엄 오닐 CAN SLIM (차트·거래량 부분)",
         grade="B", grade_note="AAII 스크린 추적 1998~2009 최고 성과 전략 / 본인 계좌는 비공개"),
    dict(key="QULLA", tab="쿨라매기 돌파", name="Qullamaggie 횡보 돌파",
         grade="B", grade_note="본인 공개 캡처 기반, 독립 감사 없음"),
    dict(key="DARVAS", tab="다바스 박스", name="니콜라스 다바스 박스 이론",
         grade="C", grade_note="수익 규모 과장 논란 (1960 뉴욕주 검찰 조사)"),
    dict(key="PULLBACK", tab="눌림목", name="국내 SNS 눌림목 매매",
         grade="B", grade_note="강의·인터뷰 기반, 기법 단독 검증 없음"),
    dict(key="MA", tab="이평선 정배열", name="국내 SNS 이동평균선 정배열·20일선 지지",
         grade="C", grade_note="증빙 없음, 교육 콘텐츠 위주"),
    # ---- 2차 추가 10개 (SNS 바이럴 기법 문서 + 성격이 다른 기법, 2026-12-09 장부터. 규칙: rules/new10_rules.md)
    dict(key="TURTLE", tab="터틀 트레이딩", name="터틀 트레이딩 시스템1 (20일 신고가 돌파)", start="2026-12-09",
         grade="B/⚠", grade_note="터틀 합계 1.75억달러 주장(책·증언), 1986년 이후 성과 급감, 원래 선물 시스템"),
    dict(key="BOLL", tab="볼린저 하단매수", name="볼린저밴드 하단 이탈 매수 (역추세)", start="2026-12-09",
         grade="C+", grade_note="제3자 백테스트(미국 ETF)에서 하단 이탈 매수가 우수, 학술 검증 아님"),
    dict(key="SUPER", tab="슈퍼트렌드", name="슈퍼트렌드 (ATR 10, 배수 3)", start="2026-12-09",
         grade="C+", grade_note="S&P500 백테스트 승률 68% 주장, 수익률은 보유보다 낮음"),
    dict(key="CLOSE", tab="종가베팅", name="종가베팅 (강한 양봉 종가 매수 → 다음날 시가 매도)", start="2026-12-09",
         grade="B/C", grade_note="대회 수상 주장(원기록 미확인), 기법 통계는 비용 미반영 자체 집계뿐"),
    dict(key="VBO", tab="변동성 돌파", name="래리 윌리엄스 변동성 돌파 (k=0.5)", start="2026-12-09",
         grade="A/C", grade_note="1987 로빈스 월드컵 선물 우승(사람), 국내 주식 비용 반영 검증 없음(기법)"),
    dict(key="STOCH", tab="스토캐스틱 반전", name="스토캐스틱 과매도 반전 (슬로우 14,3,3)", start="2026-12-09",
         grade="C", grade_note="교과서 지표, 단독 사용 성과 근거 약함"),
    dict(key="CANDLE", tab="캔들 반전", name="캔들 반전 패턴 (상승장악형·망치형)", start="2026-12-09",
         grade="C", grade_note="패턴 단독 효과는 연구마다 엇갈림"),
    dict(key="VOLACC", tab="세력 매집 거래량", name="세력 매집 거래량 (거래량 5배 횡보 양봉)", start="2026-12-09",
         grade="C", grade_note="국내 유튜브 인기 기법, 공개 검증 없음"),
    dict(key="UPPER", tab="상한가 따라잡기", name="상한가 따라잡기 (상한가 종가 매수 → 다음날 시가 매도)", start="2026-12-09",
         grade="C/⚠", grade_note="실전은 상한가 잔량 때문에 체결 자체가 어려움(모의는 체결 가정)"),
    dict(key="QUANT", tab="소형 가치 퀀트", name="소형 가치 퀀트 (시총 하위 20% 중 저PER·저PBR 10종목, 월 리밸런싱)", start="2026-12-09",
         grade="B", grade_note="소형·가치 효과는 학술 연구 다수(국내 퀀트 서적), 최근 구간 성과는 들쭉날쭉"),
]
TECH = {t["key"]: t for t in TECHS}
NEW_KEYS = {"TURTLE", "BOLL", "SUPER", "CLOSE", "VBO", "STOCH", "CANDLE", "VOLACC", "UPPER", "QUANT"}
DAYTRADE = {"CLOSE", "VBO", "UPPER"}            # 다음날 시가에 무조건 파는 하루짜리 기법
NEXTOPEN = {"BOLL", "SUPER", "STOCH", "CANDLE", "VOLACC"}   # 전날 신호 → 오늘 시가 매수
STOPBUY = {"TURTLE", "VBO"}                     # 돌파 가격에 미리 걸어 둔 매수 주문
CLOSEBUY = {"CLOSE", "UPPER"}                   # 15:37 종가 정산 때 종가 매수
COOLDOWN = {"CLOSE": 0, "VBO": 0, "UPPER": 0}   # 새 기법은 같은 날 재매수만 금지(1), 하루짜리는 제한 없음(0)

RULES = {
 "MINERVINI": dict(
   screen="추세 템플릿 8개 조건 모두 충족: 주가>150·200일선, 150일선>200일선, 200일선이 20일 전보다 높음, 50일선>150·200일선, 주가>50일선, 52주 저가 대비 +30% 이상, 52주 고가 대비 -25% 이내, 상대강도(RS) 70 이상. "
          "VCP 근사: 최근 40일을 10일씩 4구간으로 나눠 변동폭이 줄어들고(마지막 구간 변동폭 ≤ 첫 구간의 70%, ≤12%), 최근 10일 평균 거래량 < 50일 평균 [추정: VCP를 숫자로 근사].",
   entry="피벗(최근 10일 고가) 돌파 시 매수. 피벗 -5%~+5% 구간만 매수. 빈 자리가 남으면 돌파 전이라도 셋업 충족 종목으로 채움(보충매수).",
   exit="손절: 매수가 -8% 또는 최근 10일 저가 중 높은 값. 수익 +16%(손절폭 2배) 도달 시 손절선을 매수가로 상향. 종가가 50일선을 하회하면 매도.",
   est="RS는 IBD식 가중 수익률(3·6·9·12개월)로 계산한 순위 [추정]. 실적·매출 가속(SEPA 펀더멘털) 조건은 데이터 한계로 미적용."),
 "ONEIL": dict(
   screen="주가가 50·200일선 위, 52주 고가의 15% 이내, RS 80 이상, 최근 35거래일 베이스 변동폭 ≤ 25%(평평한 박스·컵 근사) [추정].",
   entry="베이스 고점(피벗) 돌파 + 당일 거래량 속도가 50일 평균의 1.4배 이상이면 '돌파확인' 매수. 피벗 대비 +5% 넘게 오르면 추격 금지. 빈 자리는 셋업 종목으로 보충.",
   exit="매수가 -8% 손절(예외 없음), +20% 익절. 8주 보유 규칙은 1개월 실험이라 미적용.",
   est="C(분기 EPS)·A(연간 EPS)·N(신제품)·I(기관) 조건은 데이터 한계로 미적용. 기술적 조건만 사용."),
 "QULLA": dict(
   screen="최근 60일 저점 대비 +30% 이상 상승한 뒤, 최근 10일 변동폭 ≤ 15% 횡보, 주가 > 20일선, 20일 평균 일중 변동폭(ADR) ≥ 3.5%.",
   entry="횡보 고점(최근 10일 고가) 돌파 시 매수. 피벗 -5%~+5%. 빈 자리는 셋업 종목으로 보충.",
   exit="손절: 매수 당일 저가(단, 매수가 -8%보다 깊지 않게, -3%보다 얕지 않게). 3거래일 경과 후 수익이면 손절선을 매수가로. 종가가 10일선 하회 시 전량 매도.",
   est="원래 기법은 3~5일 뒤 1/3 부분 익절이지만 단순화를 위해 생략 [추정]."),
 "DARVAS": dict(
   screen="52주 고가의 10% 이내. 박스 상단 = 최근 20일 최고가(형성 후 3일 이상 돌파되지 않음), 박스 하단 = 상단 형성 이후 최저가. 박스 높이 ≤ 20%.",
   entry="박스 상단 돌파 시 매수(-5%~+5%). 빈 자리는 박스 안 종목으로 보충.",
   exit="손절: 박스 하단(최대 -10%). 수익 중이면 매일 종가 후 손절선을 최근 10일 최저가로 끌어올림(새 박스 하단 추적 근사).",
   est="'3일 이상 깨지지 않는 고점' 박스 정의와 추적 손절은 해설서 기준 근사 [추정]."),
 "PULLBACK": dict(
   screen="최근 15거래일 안에 +15% 이상 장대양봉 + 거래량 50일 평균 3배 이상이 나온 뒤 조정 중. 5일선>10일선, 최근 3일 평균 거래량이 급등일의 50% 이하(거래량 감소 조정).",
   entry="주가가 10일선 이상 ~ 5일선 +2% 이하 구간(5일선 눌림)에서 매수.",
   exit="매수가 -7% 손절, +15% 익절, 종가 10일선 이탈 시 매도.",
   est="원 강의는 30% 장대양봉 기준이나 후보가 너무 적어 15%로 완화, 손절·익절 수치는 출처에 없어 통상 기준 적용 [추정]."),
 "MA": dict(
   screen="5일선>20일선>60일선>120일선 정배열, 120일선 상승 중, 주가가 20일선 -1%~+5% 범위(20일선 지지 구간).",
   entry="20일선 -1%~+5% 구간에서 매수.",
   exit="매수가 -7% 손절, 종가 20일선 이탈 시 매도. 목표가 없음(추세 유지 시 보유).",
   est="유튜브 강의들의 공통 규칙을 요약한 것으로 손절 수치는 통상 기준 [추정]."),
 "TURTLE": dict(
   screen="종가가 최근 20일 최고가의 90% 이상인 종목(돌파 대기). 거래대금 큰 순 150종목을 감시.",
   entry="당일 고가가 직전 20거래일 최고가를 넘으면 매수. 체결가 = max(시가, 20일 최고가) (미리 걸어 둔 돌파 매수 주문).",
   exit="손절: 진입가 - 2×ATR(20). 청산: 당일 저가가 직전 10거래일 최저가 아래로 내려가면 min(시가, 10일 최저가)에 매도. 둘 중 높은 가격이 매도선.",
   est="원래의 0.5N 피라미딩·1N=자본1% 비중 조절은 종목당 100만원 구조라 생략."),
 "BOLL": dict(
   screen="종가 < 볼린저 하단(20일선 - 2표준편차).",
   entry="신호 다음 날 시가에 매수(그날 첫 확인 때만).",
   exit="종가 > 20일선이면 다음 날 시가 매도. 손절 -10%(미리 걸어 둔 주문). 보유 10거래일이 지나면 다음 날 시가 매도.",
   est="신호가 많으면 거래대금 큰 순."),
 "SUPER": dict(
   screen="슈퍼트렌드(ATR 10, 배수 3)가 오늘 종가 기준 상승(녹색) 전환한 종목.",
   entry="다음 날 시가 매수.",
   exit="하락(빨강) 전환한 날 다음 날 시가 매도. 별도 손절 없음.",
   est="ATR은 와일더 평활(표준 슈퍼트렌드)로 계산."),
 "CLOSE": dict(
   screen="당일 등락률 +5%~+20%, 시장 전체 거래대금 상위 50위 이내, 종가 ≥ 고가×0.97(윗꼬리 짧음), 종가 > 5일선.",
   entry="15:37 종가 정산 때 확정 종가로 매수(실전은 15:20 전후 매수).",
   exit="다음 날 시가 매도. 손절·목표가 없음.",
   est="실전 매수 시점 가격과 확정 종가의 차이는 반영 못 함 [추정 근사]."),
 "VBO": dict(
   screen="20일 평균 거래대금 상위 150종목. 목표가 = 오늘 시가 + 0.5 × 전일 변동폭(전일 고가-저가).",
   entry="오늘 시가 > 5일선인 종목 중 당일 고가가 목표가에 닿으면 목표가에 매수(30분마다 당일 고가로 판정).",
   exit="다음 날 시가 매도. 손절 없음(원조 방식).",
   est="여러 종목이 동시에 닿으면 거래대금 큰 순(실제 돌파 시각 순서는 모름) [추정 근사]."),
 "STOCH": dict(
   screen="슬로우 스토캐스틱(14,3,3) %K가 %D를 상향 돌파하고, 돌파 전날 %K < 20.",
   entry="다음 날 시가 매수.",
   exit="%K가 80을 넘은 뒤 %D를 하향 돌파하면 다음 날 시가 매도. 손절 -7%. 보유 20거래일이 지나면 다음 날 시가 매도.",
   est="신호가 많으면 거래대금 큰 순."),
 "CANDLE": dict(
   screen="저점권(당일 저가 ≤ 직전 20일 최저가, 또는 종가 < 20일선이고 직전 3일 중 2일 이상 하락) + 상승장악형 또는 망치형(아래꼬리 ≥ 몸통×2, 윗꼬리 ≤ 몸통×0.5).",
   entry="다음 날 시가 매수. 시가가 이미 신호봉 저가 이하면 매수 안 함.",
   exit="10거래일째 종가에 매도. 손절: 신호봉 저가 이탈 시 min(시가, 신호봉 저가).",
   est="'직전 3일'은 신호일 전 3거래일로 해석."),
 "VOLACC": dict(
   screen="당일 거래량 ≥ 직전 20일 평균 × 5, 등락률 -3%~+5%, 종가 ≥ 시가.",
   entry="다음 날 시가 매수. 시가가 이미 신호일 저가 이하면 매수 안 함.",
   exit="익절 +15%(미리 걸어 둔 주문), 손절: 신호일 저가 이탈. 보유 20거래일이 지나면 다음 날 시가 매도.",
   est="신호가 많으면 거래대금 큰 순."),
 "UPPER": dict(
   screen="종가 등락률 ≥ +29.5% (상한가 마감).",
   entry="15:37 종가 정산 때 상한가(종가)로 매수했다고 가정.",
   exit="다음 날 시가 매도.",
   est="실전은 상한가 매수 잔량 때문에 체결이 안 될 가능성이 큼. 모의는 체결로 가정하고 '미체결·예외' 탭에 표시 [추정 가정]."),
 "QUANT": dict(
   screen="코스피+코스닥 보통주 중 시가총액 하위 20%, PER>0·PBR>0 (스팩·리츠·관리종목 제외). PER 순위 + PBR 순위 합이 낮은 10종목.",
   entry="시작일 시가로 10종목을 100만원씩 매수. 매월 첫 거래일 시가에 다시 골라 바뀐 종목만 교체.",
   exit="리밸런싱 때 빠진 종목만 시가 매도. 손절 없음.",
   est="PER·PBR은 네이버 금융 종목 정보(최근 결산 기준) 사용 [pykrx는 로그인 필요로 대체]. 소형주라 거래량 부족으로 일부만 체결될 수 있음."),
}

# ----------------------------------------------------------------- 공통
def now_kst():
    return dt.datetime.now(KST)

def log(msg):
    line = f"[{now_kst():%Y-%m-%d %H:%M:%S}] {msg}"
    try: print(line)
    except Exception: pass          # pythonw(창 없는 실행)에서는 콘솔 없음
    with open(LOG, "a", encoding="utf-8") as f:
        f.write(line + "\n")

def load_state():
    if os.path.exists(STATE):
        st = json.load(open(STATE, encoding="utf-8"))
    else:
        st = dict(created=now_kst().isoformat(), start_date=None, end_date=None, bench_start=None, techs={}, snapshots=[])
    for k, T in TECH.items():       # 새로 추가된 기법은 자기 시작일부터 독립 계좌로 운용
        if k not in st["techs"]:
            s = T.get("start")
            st["techs"][k] = dict(cash=CAPITAL, positions=[], trades=[], cooldown={}, start_date=s,
                                  end_date=(dt.date.fromisoformat(s) + dt.timedelta(days=EXPERIMENT_DAYS)).isoformat() if s else None,
                                  bench_start=None)
    return st

def save_state(st):
    tmp = STATE + ".tmp"
    json.dump(st, open(tmp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    os.replace(tmp, STATE)

def num(s):
    if s is None: return None
    try: return float(str(s).replace(",", ""))
    except ValueError: return None

UA = {"User-Agent": "Mozilla/5.0"}

def quotes(codes):
    """네이버 실시간 시세(장중 현재가). 반환 {code: dict(price, open, high, low, vol, chg, status, traded_at, tradable)}"""
    out = {}
    codes = list(dict.fromkeys(codes))
    for i in range(0, len(codes), 40):
        chunk = codes[i:i+40]
        for attempt in range(3):
            try:
                r = requests.get("https://polling.finance.naver.com/api/realtime/domestic/stock/" + ",".join(chunk), headers=UA, timeout=15)
                for d in r.json().get("datas", []):
                    out[d["itemCode"]] = dict(
                        price=num(d.get("closePrice")), open=num(d.get("openPrice")), high=num(d.get("highPrice")),
                        low=num(d.get("lowPrice")), vol=num(d.get("accumulatedTradingVolume")),
                        chg=num(d.get("fluctuationsRatio")), status=d.get("marketStatus"),
                        traded_at=d.get("localTradedAt"),
                        tradable=(d.get("tradeStopType", {}) or {}).get("name") == "TRADING")
                break
            except Exception as e:
                time.sleep(2)
    return out

def index_quotes():
    out = {}
    for k in ["KOSPI", "KOSDAQ"]:
        try:
            r = requests.get(f"https://polling.finance.naver.com/api/realtime/domestic/index/{k}", headers=UA, timeout=15)
            d = r.json()["datas"][0]
            out[k] = dict(price=num(d["closePrice"]), status=d.get("marketStatus"), traded_at=d.get("localTradedAt"))
        except Exception as e:
            log(f"지수 시세 실패 {k}: {e}")
    return out

# ----------------------------------------------------------------- 일봉 데이터
def krx_listing(tries=4):
    import FinanceDataReader as fdr
    for i in range(tries):
        try:
            return fdr.StockListing("KRX")
        except Exception as e:
            log(f"KRX 상장 목록 조회 실패({i+1}/{tries}): {str(e)[:120]}")
            time.sleep(10 * (i + 1))
    return None

def refresh_daily(full=False):
    import FinanceDataReader as fdr
    ppath, lpath, ipath = (os.path.join(DATA, f) for f in ("prices.pkl", "listing.pkl", "index.pkl"))
    lst = krx_listing()
    if lst is not None and len(lst) < 1000:      # 장 마감 직후 KRX가 빈 목록을 주는 경우가 있음 (12/16)
        log(f"KRX 상장 목록이 비정상({len(lst)}종목) → 직전 목록 사용"); lst = None
    if lst is None:      # 상장 목록 서버 장애: 저장해 둔 직전 목록으로 진행 (관리종목 갱신은 다음 번에)
        log("KRX 상장 목록 조회 실패 → 직전 목록으로 일봉 갱신")
        lst = pickle.load(open(lpath, "rb"))
    else:
        pickle.dump(dict(zip(lst["Code"], lst["Dept"].fillna(""))), open(os.path.join(DATA, "dept.pkl"), "wb"))   # 관리종목·상폐 확인용
    lst = lst[lst["Market"].isin(["KOSPI", "KOSDAQ", "KOSDAQ GLOBAL"])]
    lst = lst[lst["Code"].str.endswith("0")]
    lst = lst[~lst["Name"].str.contains("스팩|리츠|REIT", regex=True)]
    lst = lst[~lst["Dept"].fillna("").str.contains("관리|투자주의환기")]
    lst = lst[lst["Marcap"] >= 500e8]
    prices = {} if full or not os.path.exists(ppath) else pickle.load(open(ppath, "rb"))
    start_full = (dt.date.today() - dt.timedelta(days=420)).isoformat()

    def get(code):
        old = prices.get(code)
        start = start_full if old is None or len(old) < 200 else (old.index[-1] - pd.Timedelta(days=10)).strftime("%Y-%m-%d")
        for _ in range(3):
            try:
                df = fdr.DataReader(code, start)
                if df is None or not len(df):
                    continue
                if old is not None and start != start_full:
                    df = pd.concat([old[old.index < df.index[0]], df])
                return code, df.tail(300)
            except Exception:
                time.sleep(1)
        return code, old

    with ThreadPoolExecutor(12) as ex:
        res = dict(ex.map(get, lst["Code"].tolist()))
    prices = {k: v for k, v in res.items() if v is not None}
    if len(prices) < 500:
        raise RuntimeError(f"일봉 데이터 수신 실패({len(prices)}종목) → 다음 실행에서 재시도")
    idx = {n: fdr.DataReader(s, start_full) for n, s in [("KOSPI", "KS11"), ("KOSDAQ", "KQ11")]}
    pickle.dump(prices, open(ppath, "wb")); pickle.dump(lst, open(lpath, "wb")); pickle.dump(idx, open(ipath, "wb"))
    log(f"일봉 갱신 완료: {len(prices)}종목, 최종일 {max(v.index[-1] for v in prices.values()):%Y-%m-%d}")
    return prices, lst

def load_daily():
    return (pickle.load(open(os.path.join(DATA, "prices.pkl"), "rb")),
            pickle.load(open(os.path.join(DATA, "listing.pkl"), "rb")))

# ----------------------------------------------------------------- 지표·스크리닝
def features(df):
    if len(df) < 130: return None
    if (df[["High", "Low", "Close"]].tail(260) <= 0).any().any(): return None
    c, h, l, v = df["Close"].values.astype(float), df["High"].values.astype(float), df["Low"].values.astype(float), df["Volume"].values.astype(float)
    if c[-1] <= 0 or v[-20:].sum() == 0: return None
    ma = lambda n, off=0: c[len(c)-n-off:len(c)-off].mean() if len(c) >= n+off else np.nan
    f = dict(close=c[-1], high=h[-1], low=l[-1], date=df.index[-1])
    for n in (5, 10, 20, 50, 60, 120, 150, 200): f[f"ma{n}"] = ma(n)
    f["ma200_20"] = ma(200, 20); f["ma120_20"] = ma(120, 20)
    f["hi52"], f["lo52"] = h[-250:].max(), l[-250:].min()
    f["amt20"] = (c[-20:] * v[-20:]).mean()
    f["vol50"], f["vol10"], f["vol3"] = v[-50:].mean(), v[-10:].mean(), v[-3:].mean()
    def rng(a, b):
        hh, ll = h[len(h)-b:len(h)-a].max(), l[len(l)-b:len(l)-a].min()
        return (hh - ll) / hh
    f["r_w"] = [rng(30, 40), rng(20, 30), rng(10, 20), rng(0, 10)]
    f["hi10"], f["lo10"] = h[-10:].max(), l[-10:].min()
    f["hi35"], f["lo35"] = h[-35:].max(), l[-35:].min()
    f["min60"] = c[-60:].min()
    f["adr20"] = np.mean(h[-20:] / l[-20:] - 1)
    rets = []
    for n in (63, 126, 189, 252):
        rets.append(c[-1] / c[-n-1] - 1 if len(c) > n else np.nan)
    f["rs_raw"] = 0.4*rets[0] + 0.2*rets[1] + 0.2*rets[2] + 0.2*rets[3] if not np.isnan(rets[3]) else (
        0.4*rets[0] + 0.3*rets[1] + 0.3*rets[2] if not np.isnan(rets[2]) else np.nan)
    f["ret63"] = rets[0]
    # 다바스 박스: 최근 20일 최고가가 형성된 지 3일 이상
    i_top = len(h) - 20 + int(np.argmax(h[-20:]))
    f["box_top"], f["box_age"] = h[i_top], len(h) - 1 - i_top
    f["box_bot"] = l[i_top:].min()
    # 눌림목: 최근 15일 내 급등일
    chg = c[1:] / c[:-1] - 1
    surge = None
    for j in range(len(c) - 15, len(c)):
        if chg[j-1] >= 0.15 and v[j] >= 3 * v[max(0, j-50):j].mean():
            surge = j
    f["surge_age"] = None if surge is None else len(c) - 1 - surge
    f["surge_vol"] = None if surge is None else v[surge]
    f["surge_chg"] = None if surge is None else chg[surge-1]
    # ---- 2차 추가 기법용 지표 (모두 이 봉 = 신호일 기준. 다음 거래일 매매에 사용)
    o = df["Open"].values.astype(float)
    op1 = o[-1] if o[-1] > 0 else c[-1]
    op2 = o[-2] if o[-2] > 0 else c[-2]
    f["open"] = op1
    f["hi20"] = h[-20:].max()                      # 다음 날 기준 '직전 20일 최고가'
    tr = np.maximum(h[1:]-l[1:], np.maximum(np.abs(h[1:]-c[:-1]), np.abs(l[1:]-c[:-1])))
    f["atr20"] = tr[-20:].mean()
    f["bb_lo"] = f["ma20"] - 2*c[-20:].std()
    f["chg1"] = c[-1]/c[-2] - 1
    f["amt1"] = c[-1]*v[-1]
    f["vol1"], f["vol20p"] = v[-1], v[-21:-1].mean()
    f["rng1"] = h[-1] - l[-1]
    f["lo20p"] = l[-21:-1].min()
    f["st_up"], f["st_flip_up"], f["st_flip_dn"] = supertrend(h[-200:], l[-200:], c[-200:])
    fk = []
    for i in range(len(c)-7, len(c)):
        hh, ll = h[i-13:i+1].max(), l[i-13:i+1].min()
        fk.append((c[i]-ll)/(hh-ll)*100 if hh > ll else 50.0)
    sk = [np.mean(fk[i-2:i+1]) for i in range(2, 7)]          # 슬로우 %K (14,3)
    sdd = [np.mean(sk[i-2:i+1]) for i in range(2, 5)]         # 슬로우 %D (3)
    k1, k0, d1, d0 = sk[-1], sk[-2], sdd[-1], sdd[-2]
    f["k"], f["d"] = k1, d1
    f["k_up"] = bool(k1 > d1 and k0 <= d0 and k0 < 20)
    f["k_dn"] = bool(k1 < d1 and k0 >= d0)
    body = abs(c[-1]-op1); lower = min(op1, c[-1]) - l[-1]; upper = h[-1] - max(op1, c[-1])
    downs = sum(1 for j in (-4, -3, -2) if c[j] < c[j-1])
    lowzone = l[-1] <= f["lo20p"] or (c[-1] < f["ma20"] and downs >= 2)
    engulf = c[-2] < op2 and c[-1] > op1 and op1 <= c[-2] and c[-1] >= op2
    hammer = body > 0 and lower >= 2*body and upper <= 0.5*body
    f["candle"] = ("상승장악형" if engulf else "망치형" if hammer else None) if lowzone else None
    return f

def supertrend(h, l, c, n=10, m=3.0):
    """표준 슈퍼트렌드(ATR n, 배수 m). 반환 (지금 상승 상태, 오늘 상승 전환, 오늘 하락 전환)."""
    N = len(c)
    tr = np.empty(N); tr[0] = h[0] - l[0]
    tr[1:] = np.maximum(h[1:]-l[1:], np.maximum(np.abs(h[1:]-c[:-1]), np.abs(l[1:]-c[:-1])))
    atr = np.full(N, np.nan); atr[n-1] = tr[:n].mean()
    for i in range(n, N): atr[i] = (atr[i-1]*(n-1) + tr[i]) / n
    hl2 = (h + l) / 2
    fu = fd = None; trend = 1; tr_hist = []
    for i in range(n-1, N):
        bu, bd = hl2[i] - m*atr[i], hl2[i] + m*atr[i]
        if fu is None:
            fu, fd = bu, bd; tr_hist.append(trend); continue
        pu, pd_ = fu, fd
        fu = max(bu, pu) if c[i-1] > pu else bu
        fd = min(bd, pd_) if c[i-1] < pd_ else bd
        if trend == -1 and c[i] > pd_: trend = 1
        elif trend == 1 and c[i] < pu: trend = -1
        tr_hist.append(trend)
    return tr_hist[-1] == 1, tr_hist[-1] == 1 and tr_hist[-2] == -1, tr_hist[-1] == -1 and tr_hist[-2] == 1

def screen_new(res, base, f, c, amt1_rank):
    """2차 추가 기법 후보 (신호일 = 이 봉). 정렬 점수는 거래대금(신호가 많으면 거래대금 큰 순)."""
    b = dict(base, lo=0, hi=1e18, breakout=False, score=f["amt20"] / 1e8)
    if c >= f["hi20"] * 0.90:
        res["TURTLE"].append(dict(b, level=f["hi20"], atr20=f["atr20"],
            reason=f"20일 최고가 {f['hi20']:,.0f} 돌파 대기(현재 {c/f['hi20']*100-100:+.1f}%), ATR20 {f['atr20']:,.0f}"))
    res["VBO"].append(dict(b, rng1=f["rng1"], reason=f"전일 변동폭 {f['rng1']:,.0f}, 5일선 {f['ma5']:,.0f}"))
    if c < f["bb_lo"]:
        res["BOLL"].append(dict(b, reason=f"종가 {c:,.0f} < 볼린저 하단 {f['bb_lo']:,.0f}, 20일선 {f['ma20']:,.0f}"))
    if f["st_flip_up"]:
        res["SUPER"].append(dict(b, reason="슈퍼트렌드(10,3) 상승 전환"))
    if 0.05 <= f["chg1"] <= 0.20 and amt1_rank <= 50 and c >= f["high"] * 0.97 and c > f["ma5"]:
        res["CLOSE"].append(dict(b, score=f["amt1"] / 1e8,
            reason=f"당일 {f['chg1']*100:+.1f}%, 거래대금 {f['amt1']/1e8:,.0f}억(시장 {amt1_rank:.0f}위), 고가 대비 {c/f['high']*100-100:.1f}%"))
    if f["k_up"]:
        res["STOCH"].append(dict(b, reason=f"스토캐스틱 %K {f['k']:.0f} > %D {f['d']:.0f} 상향 돌파(전일 %K 20 미만)"))
    if f["candle"]:
        res["CANDLE"].append(dict(b, stop_px=f["low"], reason=f"저점권 {f['candle']}, 신호봉 저가 {f['low']:,.0f}"))
    if f["vol20p"] > 0 and f["vol1"] >= 5 * f["vol20p"] and -0.03 <= f["chg1"] <= 0.05 and c >= f["open"]:
        res["VOLACC"].append(dict(b, stop_px=f["low"],
            reason=f"거래량 {f['vol1']/f['vol20p']:.1f}배, 등락률 {f['chg1']*100:+.1f}%, 양봉, 신호일 저가 {f['low']:,.0f}"))
    if f["chg1"] >= LIMIT_PCT / 100:
        res["UPPER"].append(dict(b, score=f["amt1"] / 1e8, reason=f"상한가 마감 {f['chg1']*100:+.1f}%, 거래대금 {f['amt1']/1e8:,.0f}억"))

def quant_select(force=False):
    """소형 가치 퀀트 종목 선정 (월 1회). 시가총액 하위 20% 중 PER·PBR 순위 합 하위 10종목."""
    p = os.path.join(DATA, "quant.json")
    month = now_kst().strftime("%Y-%m")
    if not force and os.path.exists(p):
        old = json.load(open(p, encoding="utf-8"))
        if old.get("month") == month: return old
    import FinanceDataReader as fdr
    lst = krx_listing()
    if lst is None: raise RuntimeError("KRX 상장 목록 조회 실패")
    lst = lst[lst["Market"].isin(["KOSPI", "KOSDAQ", "KOSDAQ GLOBAL"]) & lst["Code"].str.endswith("0")]
    lst = lst[~lst["Name"].str.contains("스팩|리츠|REIT", regex=True) & ~lst["Dept"].fillna("").str.contains("관리|투자주의환기")]
    lst = lst[lst["Marcap"] > 0].sort_values("Marcap")
    small = lst.head(int(len(lst) * 0.2))

    def fund(code):
        for _ in range(3):
            try:
                d = requests.get(f"https://m.stock.naver.com/api/stock/{code}/integration", headers=UA, timeout=10).json()
                v = {x.get("code"): x.get("value") for x in d.get("totalInfos", [])}
                g = lambda k: num(str(v.get(k) or "").replace("배", "").replace("N/A", "")) if v.get(k) else None
                return code, g("per"), g("pbr")
            except Exception:
                time.sleep(1)
        return code, None, None
    with ThreadPoolExecutor(8) as ex:
        fd = {c: (per, pbr) for c, per, pbr in ex.map(fund, small["Code"].tolist())}
    small = small.assign(PER=[fd[c][0] for c in small["Code"]], PBR=[fd[c][1] for c in small["Code"]])
    ok = small[(small["PER"] > 0) & (small["PBR"] > 0) & (small["Close"] <= PER_STOCK) & (small["Volume"] > 0)].copy()
    ok["score"] = ok["PER"].rank() + ok["PBR"].rank()
    ok = ok.sort_values("score").head(SLOTS)
    out = dict(month=month, created=now_kst().isoformat(), small_n=len(small), valid_n=int(((small["PER"] > 0) & (small["PBR"] > 0)).sum()),
               picks=[dict(code=r.Code, name=r.Name, market=r.Market.replace(" GLOBAL", ""), close=float(r.Close),
                           amt20=float(r.Amount), lo=0, hi=1e18, breakout=False, score=-float(r.score),
                           reason=f"시총 {r.Marcap/1e8:,.0f}억(하위 20%), PER {r.PER:.1f}, PBR {r.PBR:.2f}")
                      for r in ok.itertuples()])
    json.dump(out, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    log(f"소형 가치 퀀트 선정 {month}: 소형주 {len(small)}개 중 PER·PBR 유효 {out['valid_n']}개 → " + ", ".join(x["name"] for x in out["picks"]))
    return out

def screen(prices, lst):
    names = lst.set_index("Code")[["Name", "Market"]].to_dict("index")
    allf = {}
    for code, df in prices.items():
        try:
            f = features(df)
        except Exception:
            f = None
        if f and code in names:
            allf[code] = f
    feats = {k: f for k, f in allf.items() if f["amt20"] >= MIN_AMOUNT20 and f["close"] <= PER_STOCK}
    rs = pd.Series({k: f["rs_raw"] for k, f in feats.items()}).dropna().rank(pct=True) * 99
    last_date = max(f["date"] for f in feats.values())
    feats = {k: f for k, f in feats.items() if f["date"] == last_date}   # 거래정지 등 최신 봉 없는 종목 제외
    allf = {k: f for k, f in allf.items() if f["date"] == last_date}
    amt1_rank = pd.Series({k: f["amt1"] for k, f in allf.items()}).rank(ascending=False)   # 전체 시장 당일 거래대금 순위
    res = {k: [] for k in TECH}
    for code, f in feats.items():
        f["rs"] = float(rs.get(code, np.nan))
        nm = names[code]
        base = dict(code=code, name=nm["Name"], market=nm["Market"].replace(" GLOBAL", ""), close=f["close"],
                    rs=round(f["rs"], 1) if not np.isnan(f["rs"]) else None, amt20=f["amt20"],
                    ma5=f["ma5"], ma10=f["ma10"], ma20=f["ma20"], ma50=f["ma50"], vol50=f["vol50"],
                    lo10=f["lo10"], adr=f["adr20"])
        c = f["close"]
        # 1 미너비니
        tt = [c > f["ma150"], c > f["ma200"], f["ma150"] > f["ma200"], f["ma200"] > f["ma200_20"],
              f["ma50"] > f["ma150"], f["ma50"] > f["ma200"], c > f["ma50"], c >= f["lo52"]*1.3,
              c >= f["hi52"]*0.75, f["rs"] >= 70]
        rw = f["r_w"]
        vcp = rw[3] <= rw[0]*0.7 and rw[3] <= 0.12 and rw[3] <= rw[1] and f["vol10"] < f["vol50"]
        relax_zone = dict(lo=c*0.92, hi=c*1.06, breakout=False, relaxed=True)
        if all(tt) and vcp:
            piv = f["hi10"]
            res["MINERVINI"].append(dict(base, pivot=piv, lo=piv*0.95, hi=piv*1.05, breakout=True,
                score=f["rs"] - rw[3]*100,
                reason=f"추세템플릿 8/8, RS {f['rs']:.0f}, 수축 {rw[0]*100:.0f}%→{rw[1]*100:.0f}%→{rw[2]*100:.0f}%→{rw[3]*100:.0f}%, 10일 거래량/50일 {f['vol10']/f['vol50']:.2f}"))
        elif all(tt):
            res["MINERVINI"].append(dict(base, pivot=f["hi10"], **relax_zone, score=f["rs"] - 1000,
                reason=f"[완화] 추세템플릿 8/8 충족, VCP 미확인, RS {f['rs']:.0f}"))
        # 2 오닐
        base_rng = (f["hi35"] - f["lo35"]) / f["hi35"]
        if c > f["ma50"] and c > f["ma200"] and c >= f["hi52"]*0.85 and f["rs"] >= 80 and base_rng <= 0.25:
            piv = f["hi35"]
            res["ONEIL"].append(dict(base, pivot=piv, lo=piv*0.95, hi=piv*1.05, breakout=True, need_vol=True,
                score=f["rs"] - base_rng*50,
                reason=f"RS {f['rs']:.0f}, 52주 고가 대비 {c/f['hi52']*100-100:.1f}%, 35일 베이스 폭 {base_rng*100:.0f}%, 피벗 {piv:,.0f}"))
        elif c > f["ma50"] and c > f["ma200"] and c >= f["hi52"]*0.75 and f["rs"] >= 70 and base_rng <= 0.40:
            res["ONEIL"].append(dict(base, pivot=f["hi35"], **relax_zone, score=f["rs"] - base_rng*50 - 1000,
                reason=f"[완화] RS {f['rs']:.0f}, 52주 고가 대비 {c/f['hi52']*100-100:.1f}%, 베이스 폭 {base_rng*100:.0f}%"))
        # 3 쿨라매기
        rng10 = (f["hi10"] - f["lo10"]) / f["hi10"]
        if f["lo10"] >= f["min60"]*1.3 and rng10 <= 0.15 and c > f["ma20"] and f["adr20"] >= 0.035:
            piv = f["hi10"]
            res["QULLA"].append(dict(base, pivot=piv, lo=piv*0.95, hi=piv*1.05, breakout=True,
                score=(f["lo10"]/f["min60"]-1)*100 - rng10*100,
                reason=f"60일 저점 대비 +{(f['lo10']/f['min60']-1)*100:.0f}% 후 10일 횡보폭 {rng10*100:.0f}%, ADR {f['adr20']*100:.1f}%"))
        elif f["lo10"] >= f["min60"]*1.2 and rng10 <= 0.22 and c > f["ma20"] and f["adr20"] >= 0.03:
            res["QULLA"].append(dict(base, pivot=f["hi10"], **relax_zone,
                score=(f["lo10"]/f["min60"]-1)*100 - rng10*100 - 1000,
                reason=f"[완화] 60일 저점 대비 +{(f['lo10']/f['min60']-1)*100:.0f}%, 10일 횡보폭 {rng10*100:.0f}%, ADR {f['adr20']*100:.1f}%"))
        # 4 다바스
        box_h = (f["box_top"] - f["box_bot"]) / f["box_top"]
        if c >= f["hi52"]*0.9 and f["box_age"] >= 3 and box_h <= 0.20 and c >= f["box_bot"]:
            piv = f["box_top"]
            res["DARVAS"].append(dict(base, pivot=piv, lo=piv*0.95, hi=piv*1.05, breakout=True, box_bot=f["box_bot"],
                score=(f["rs"] if not np.isnan(f["rs"]) else 50) - box_h*100,
                reason=f"박스 {f['box_bot']:,.0f}~{f['box_top']:,.0f} (높이 {box_h*100:.0f}%, 상단 형성 {f['box_age']}일 전), 52주 고가 대비 {c/f['hi52']*100-100:.1f}%"))
        elif c >= f["hi52"]*0.8 and f["box_age"] >= 3 and box_h <= 0.30 and c > f["ma50"]:
            res["DARVAS"].append(dict(base, pivot=f["box_top"], **relax_zone, box_bot=f["box_bot"],
                score=(f["rs"] if not np.isnan(f["rs"]) else 50) - box_h*100 - 1000,
                reason=f"[완화] 박스 {f['box_bot']:,.0f}~{f['box_top']:,.0f} (높이 {box_h*100:.0f}%), 52주 고가 대비 {c/f['hi52']*100-100:.1f}%"))
        # 5 눌림목
        if f["surge_age"] is not None and f["surge_age"] >= 2 and f["ma5"] > f["ma10"] and f["vol3"] <= 0.5*f["surge_vol"] \
                and f["ma10"]*0.98 <= c <= f["ma5"]*1.03:
            res["PULLBACK"].append(dict(base, pivot=f["ma5"], lo=f["ma10"], hi=f["ma5"]*1.02, breakout=False,
                score=f["surge_chg"]*100 - abs(c/f["ma5"]-1)*100,
                reason=f"{f['surge_age']}일 전 +{f['surge_chg']*100:.0f}% 급등(거래량 3배↑) 후 거래량 감소 조정, 5일선 {f['ma5']:,.0f}"))
        # 6 이평선 정배열
        if f["ma5"] > f["ma20"] > f["ma60"] > f["ma120"] and f["ma120"] > f["ma120_20"] and f["ma20"]*0.99 <= c <= f["ma20"]*1.05:
            res["MA"].append(dict(base, pivot=f["ma20"], lo=f["ma20"]*0.99, hi=f["ma20"]*1.05, breakout=False,
                score=(f["rs"] if not np.isnan(f["rs"]) else 50) - abs(c/f["ma20"]-1)*100,
                reason=f"정배열(5>20>60>120), 20일선 {f['ma20']:,.0f} 대비 {(c/f['ma20']-1)*100:+.1f}%, RS {f['rs']:.0f}"))
        screen_new(res, base, f, c, amt1_rank.get(code, 9999))
    for k in res:
        res[k].sort(key=lambda d: -d["score"])
    qp = os.path.join(DATA, "quant.json")
    if os.path.exists(qp): res["QUANT"] = json.load(open(qp, encoding="utf-8")).get("picks", [])
    out = dict(asof=str(last_date.date()), universe=len(prices), liquid=len(feats), cands=res,
               created=now_kst().isoformat())
    pickle.dump(out, open(os.path.join(DATA, "screen.pkl"), "wb"))
    pickle.dump({k: dict(ma10=f["ma10"], ma20=f["ma20"], ma50=f["ma50"], lo10=f["lo10"], close=f["close"], date=str(f["date"].date()),
                         st_up=f["st_up"], st_flip_dn=f["st_flip_dn"], k=f["k"], k_dn=f["k_dn"])
                 for k, f in allf.items()}, open(os.path.join(DATA, "feats.pkl"), "wb"))
    log("스크리닝 " + out["asof"] + " 기준: " + ", ".join(f"{k} {len(v)}" for k, v in res.items()))
    return out

def load_screen():
    p = os.path.join(DATA, "screen.pkl")
    return pickle.load(open(p, "rb")) if os.path.exists(p) else None


# ----------------------------------------------------------------- 매매 (예외 처리 포함)
FILL_CAP = 0.10        # 한 번에 체결 가능한 수량 = 당일 누적 거래량의 10% [추정: 호가 잔량 데이터가 없어 거래량으로 근사]
LIMIT_PCT = 29.5       # 등락률 ±29.5% 이상이면 상한가·하한가로 간주 (가격제한폭 ±30%)

EXC_RULES = [
    ("매수 물량 없음", "상한가(+29.5% 이상)·거래정지·당일 거래량 0(시가 미형성)이면 매수하지 않고 미체결로 기록. 그 종목은 건너뛰고 다음 순위 후보를 매수. 다음 실행(30분 뒤)에 다시 후보로 검토."),
    ("매수 부분 체결", "주문 수량이 당일 누적 거래량의 10%를 넘으면 10%까지만 체결. 남은 수량은 다음 실행 때 가격이 아직 매수 구간 안이면 추가 체결, 구간을 벗어나면 잔량 취소(그 종목은 체결된 수량만 보유)."),
    ("매도 매수자 없음", "하한가(-29.5% 이하)·거래정지면 매도 미체결로 기록하고 '매도 대기'로 표시. 매 실행마다 재시도하고, 한 번 나온 매도 신호는 가격이 회복돼도 취소하지 않음. 그동안 평가는 현재가(정지 시 마지막 가격)로 함."),
    ("매도 부분 체결", "매도 수량이 당일 누적 거래량의 10%를 넘으면 10%까지만 체결하고 나머지는 매도 대기로 다음 실행에 재시도."),
    ("손절·목표가 주문", "손절가·목표가는 증권사에 미리 걸어 둔 주문처럼 처리. 30분마다 확인할 때 지난 확인 이후 당일 저가가 손절가 이하로 내려갔으면 손절가에, 고가가 목표가 이상이면 목표가에 판 것으로 기록. 매수 전에 찍힌 저가·고가는 제외. 같은 구간에 둘 다 찍었으면 보수적으로 손절로 처리."),
    ("손절선 아래 갭", "장 시작부터 손절가 아래(또는 목표가 위)로 갭이 나면 손절가가 아니라 시가에 체결(실제 스톱 주문과 같은 불리·유리한 체결)."),
    ("시세 조회 실패", "시세를 못 받은 종목은 그 실행에서 매매하지 않고 다음 실행에 재시도. 전체 조회가 실패하면 그 실행을 통째로 건너뜀."),
    ("데이터 누락", "종가 정산 때 일봉 지표가 없는 보유 종목은 이동평균 이탈 규칙을 건너뛰고 손절·목표가 규칙만 적용."),
    ("관리종목·상장폐지", "보유 종목이 관리종목·투자주의환기종목으로 지정되거나 상장 목록에서 빠지면 다음 장중 실행에 전량 매도(매도 대기). 거래정지면 해제될 때까지 대기."),
    ("현금 부족", "종목당 100만원보다 현금이 적으면 남은 현금 안에서 살 수 있는 만큼 매수. 1주도 못 사면 매수하지 않고 기록."),
    ("신호 충돌", "같은 실행에서 여러 신호가 나면 우선순위: 매도 대기 처리 > 손절 > 목표가 > 이동평균 이탈 > 손절선 상향. 매도한 종목은 5일간 같은 기법에서 재매수 금지. 다른 기법 계좌끼리는 서로 영향 없음."),
    ("후보 부족", "매수 구간 안에 있는 후보가 없으면 빈 자리는 현금으로 두고 30분마다 다시 시도. 10종목이 다 안 차도 억지로 사지 않음."),
]

def exc(st, tk, code, name, kind, detail, action, ts):
    """미체결·예외 기록. 같은 날 같은 (기법, 종목, 유형)은 한 번만 남김."""
    key = f"{ts[:10]}|{tk}|{code}|{kind}"
    seen = st.setdefault("exc_keys", [])
    if key in seen: return
    seen.append(key); st["exc_keys"] = seen[-3000:]
    st.setdefault("exceptions", []).append(dict(ts=ts, tech=tk, code=code, name=name, kind=kind, detail=detail, action=action))
    log(f"[{tk}] 예외 {kind}: {name} {detail} → {action}")

def limit_state(q):
    c = q.get("chg") or 0
    return "상한가" if c >= LIMIT_PCT else "하한가" if c <= -LIMIT_PCT else None

def fill_cap(q, want):
    vol = q.get("vol") or 0
    return min(want, int(vol * FILL_CAP))

def sell(st, tk, pos, price, ts, reason, q=None):
    """매도 시도. 체결 못 하거나 일부만 되면 pos['pending_sell']에 사유를 남겨 다음 실행에 재시도."""
    t = st["techs"][tk]
    pos["pending_sell"] = pos.get("pending_sell") or reason
    reason = pos["pending_sell"]
    if q is not None:
        if not q.get("tradable"):
            exc(st, tk, pos["code"], pos["name"], "매도 미체결(거래정지)", f"매도 신호: {reason}", "매도 대기, 다음 실행 재시도", ts); return False
        if limit_state(q) == "하한가":
            exc(st, tk, pos["code"], pos["name"], "매도 미체결(하한가·매수자 없음)", f"등락률 {q['chg']:.1f}%, 매도 신호: {reason}", "매도 대기, 다음 실행 재시도", ts); return False
        n = fill_cap(q, pos["qty"])
        if n < 1:
            exc(st, tk, pos["code"], pos["name"], "매도 미체결(거래량 부족)", f"당일 거래량 {q.get('vol') or 0:,.0f}주", "매도 대기, 다음 실행 재시도", ts); return False
    else:
        n = pos["qty"]
    basis = pos["cost_basis"] * n / pos["qty"]
    gross = n * price
    cost = gross * (COMMISSION + SELL_TAX)
    t["cash"] += gross - cost
    pnl = gross - cost - basis
    partial = n < pos["qty"]
    t["trades"].append(dict(ts=ts, side="매도" + ("(부분)" if partial else ""), code=pos["code"], name=pos["name"], price=price, qty=n,
                            amount=gross, fee=cost, pnl=pnl, ret=pnl/basis, reason=reason,
                            entry_ts=pos["entry_ts"], entry_price=pos["entry_price"]))
    log(f"[{tk}] 매도 {pos['name']} {n}주 @{price:,.0f} 손익 {pnl:,.0f} ({reason})")
    if partial:
        pos["qty"] -= n; pos["cost_basis"] -= basis
        exc(st, tk, pos["code"], pos["name"], "매도 부분 체결", f"{n}주 체결, {pos['qty']}주 남음 (거래량 10% 한도)", "잔량 매도 대기", ts)
        return False
    t["positions"].remove(pos)
    t["cooldown"][pos["code"]] = ts[:10]
    return True

def initial_stop(tk, price, cand, q):
    if tk == "MINERVINI": s = max(price*0.92, cand.get("lo10", 0)); s = min(s, price*0.97)
    elif tk == "ONEIL": s = price*0.92
    elif tk == "QULLA": s = min(max((q or {}).get("low") or 0, price*0.92), price*0.97)
    elif tk == "DARVAS": s = min(max(cand.get("box_bot", 0), price*0.90), price*0.97)
    elif tk == "TURTLE": s = max(price - 2*cand["atr20"], cand.get("lo10", 0))
    elif tk == "BOLL": s = price*0.90
    elif tk == "STOCH": s = price*0.93
    elif tk in ("CANDLE", "VOLACC"): s = cand["stop_px"]
    elif tk in NEW_KEYS: s = 0          # 손절 없음 (슈퍼트렌드·하루짜리·퀀트)
    else: s = price*0.93
    return s

TARGET = {"ONEIL": 1.20, "PULLBACK": 1.15, "VOLACC": 1.15}

def buy_check(st, tk, c, q, ts):
    """매수 가능 여부. 불가하면 예외 기록 후 False."""
    if not q or not q.get("price"):
        exc(st, tk, c["code"], c["name"], "매수 보류(시세 없음)", "시세 조회 실패", "다음 후보로", ts); return False
    if not q.get("tradable"):
        exc(st, tk, c["code"], c["name"], "매수 미체결(거래정지)", "거래정지 종목", "다음 후보로", ts); return False
    if limit_state(q) == "상한가":
        exc(st, tk, c["code"], c["name"], "매수 미체결(상한가·물량 없음)", f"등락률 {q['chg']:.1f}%", "다음 후보로", ts); return False
    if not q.get("vol"):
        exc(st, tk, c["code"], c["name"], "매수 미체결(거래 없음)", "당일 거래량 0 (시가 미형성)", "다음 후보로, 다음 실행 재검토", ts); return False
    return True

def buy(st, tk, cand, price, ts, q, entry_type):
    t = st["techs"][tk]
    budget = min(PER_STOCK, t["cash"])
    want = int(budget // (price * (1 + COMMISSION)))
    if want < 1:
        exc(st, tk, cand["code"], cand["name"], "매수 불가(현금 부족)", f"현금 {t['cash']:,.0f}원 < 주가 {price:,.0f}원", "빈 자리 유지", ts)
        return False
    qty = fill_cap(q, want)
    if qty < 1:
        exc(st, tk, cand["code"], cand["name"], "매수 미체결(거래량 부족)", f"당일 거래량 {q.get('vol') or 0:,.0f}주", "다음 후보로", ts)
        return False
    gross = qty * price; fee = gross * COMMISSION
    t["cash"] -= gross + fee
    pos = dict(code=cand["code"], name=cand["name"], market=cand["market"], entry_ts=ts, entry_price=price, qty=qty,
               cost_basis=gross+fee, stop=initial_stop(tk, price, cand, q),
               target=price*TARGET[tk] if tk in TARGET else None, entry_type=entry_type,
               reason=cand["reason"], last_price=price, days_held=0,
               seen_date=ts[:10], seen_low=q.get("low") or price, seen_high=q.get("high") or price,   # 매수 전 저가·고가는 손절·목표 판단에서 제외
               want_qty=want if qty < want and tk not in NEW_KEYS else None, zone=[cand["lo"], cand["hi"]])
    if tk == "TURTLE":
        pos["stop0"] = price - 2*cand["atr20"]
        pos["stop_label"] = "10일 최저가 이탈 청산 주문 체결" if pos["stop"] > pos["stop0"] else "손절 주문 체결(진입가-2ATR)"
    t["positions"].append(pos)
    t["trades"].append(dict(ts=ts, side="매수" + ("(부분)" if qty < want else ""), code=pos["code"], name=pos["name"], price=price, qty=qty,
                            amount=gross, fee=fee, pnl=None, ret=None, reason=f"{entry_type}: {cand['reason']}",
                            entry_ts=ts, entry_price=price))
    log(f"[{tk}] 매수 {pos['name']} {qty}주 @{price:,.0f} ({entry_type})")
    if qty < want:
        exc(st, tk, pos["code"], pos["name"], "매수 부분 체결", f"{qty}/{want}주 체결 (거래량 10% 한도)",
            "잔량 취소(신호 기법은 추가 매수 안 함)" if tk in NEW_KEYS else "잔량은 다음 실행에 매수 구간이면 추가 체결", ts)
    return True

def top_up(st, tk, pos, q, ts):
    """부분 체결된 매수 잔량 처리."""
    t = st["techs"][tk]
    need = pos["want_qty"] - pos["qty"]; p = q["price"]
    lo, hi = pos.get("zone") or [0, 1e18]
    if not (lo <= p <= hi) or limit_state(q) or not q.get("tradable"):
        exc(st, tk, pos["code"], pos["name"], "매수 잔량 취소", f"{need}주 미체결, 현재가 {p:,.0f}가 매수 구간 밖이거나 거래 불가", f"{pos['qty']}주만 보유", ts)
        pos["want_qty"] = None; return
    n = min(fill_cap(q, need), int(t["cash"] // (p * (1 + COMMISSION))))
    if n < 1: return
    gross = n * p; fee = gross * COMMISSION
    t["cash"] -= gross + fee
    pos["entry_price"] = (pos["entry_price"] * pos["qty"] + gross) / (pos["qty"] + n)   # 평균 매수가
    pos["qty"] += n; pos["cost_basis"] += gross + fee
    t["trades"].append(dict(ts=ts, side="매수(잔량)", code=pos["code"], name=pos["name"], price=p, qty=n, amount=gross, fee=fee,
                            pnl=None, ret=None, reason="부분 체결 잔량 추가 매수", entry_ts=pos["entry_ts"], entry_price=pos["entry_price"]))
    if pos["qty"] >= pos["want_qty"]: pos["want_qty"] = None

def check_listing_status(st, ts):
    """관리종목 지정·상장폐지 여부 (일봉 갱신 때 저장한 전체 상장 목록 기준)."""
    p = os.path.join(DATA, "dept.pkl")
    if not os.path.exists(p): return
    dept = pickle.load(open(p, "rb"))
    for tk, t in st["techs"].items():
        for pos in t["positions"]:
            if pos.get("pending_sell"): continue
            d = dept.get(pos["code"])
            if d is None:
                pos["pending_sell"] = "상장 목록에서 제외(상장폐지·정리매매 가능성)"
            elif any(w in str(d) for w in ("관리", "투자주의환기")):
                pos["pending_sell"] = f"{d} 지정"
            else:
                continue
            exc(st, tk, pos["code"], pos["name"], "관리종목·상장폐지", pos["pending_sell"], "다음 장중 실행에 전량 매도", ts)

def session_fraction(now):
    o = now.replace(hour=9, minute=0, second=0, microsecond=0)
    return min(1.0, max(0.05, (now - o).total_seconds() / (390*60)))

def new_tech_run(st, tk, t, qs, feats, scr, qpicks, ts, eod, active):
    """2차 추가 10개 기법: 다음날 시가 매수·매도, 돌파 매수 주문, 종가 매수, 월 리밸런싱."""
    today = ts[:10]
    first = (not eod) and t.get("open_day") != today      # 오늘 첫 장중 확인 = 시가 주문 처리 시점
    fresh = scr["asof"] < today                            # 장중에는 전 거래일 신호
    # 1) 보유 종목
    for pos in list(t["positions"]):
        q = qs.get(pos["code"])
        if not q or not q.get("price"):
            exc(st, tk, pos["code"], pos["name"], "시세 조회 실패", "보유 종목 시세 없음", "이번 실행 매매 보류, 평가는 마지막 가격", ts); continue
        p = q["price"]; pos["last_price"] = p
        if not active: continue
        op = q.get("open") or p
        if pos.get("pending_sell"):
            sell(st, tk, pos, p, ts, pos["pending_sell"], q); continue
        so = pos.get("sell_open")
        if so and pos.get("sell_open_set", today) < today:
            if eod: sell(st, tk, pos, p, ts, so + " (장중 확인 누락, 종가 체결)", q)
            else:   sell(st, tk, pos, op, ts, f"{so} (시가 {op:,.0f})", q)
            continue
        if stop_target(st, tk, pos, q, p, ts): continue
        if not eod: continue
        if pos["entry_ts"][:10] < today:
            pos["days_held"] = pos.get("days_held", 0) + 1
        dh = pos["days_held"]
        if tk in DAYTRADE or tk == "QUANT": continue
        f = feats.get(pos["code"])
        if f is None:
            exc(st, tk, pos["code"], pos["name"], "데이터 누락", "종가 정산용 일봉 지표 없음", "종가 규칙 건너뜀, 손절·목표가만 적용", ts); continue
        flag = None
        if tk == "TURTLE":
            if f["lo10"] > pos["stop0"]:
                pos["stop"], pos["stop_label"] = f["lo10"], "10일 최저가 이탈 청산 주문 체결"
            else:
                pos["stop"], pos["stop_label"] = pos["stop0"], "손절 주문 체결(진입가-2ATR)"
        elif tk == "BOLL":
            if p > f["ma20"]: flag = f"종가 {p:,.0f} > 20일선 {f['ma20']:,.0f} → 다음날 시가 매도"
            elif dh >= 10: flag = "보유 10거래일 경과 → 다음날 시가 매도"
        elif tk == "SUPER":
            if not f["st_up"]: flag = "슈퍼트렌드 하락 전환 → 다음날 시가 매도"
        elif tk == "STOCH":
            if f["k"] >= 80: pos["k80"] = True
            if pos.get("k80") and f["k_dn"]: flag = f"%K 80 도달 후 %D 하향 돌파(%K {f['k']:.0f}) → 다음날 시가 매도"
            elif dh >= 20: flag = "보유 20거래일 경과 → 다음날 시가 매도"
        elif tk == "CANDLE":
            if dh >= 9:
                sell(st, tk, pos, p, ts, "10거래일째 종가 매도", q); continue
        elif tk == "VOLACC":
            if dh >= 20: flag = "보유 20거래일 경과 → 다음날 시가 매도"
        if flag and not pos.get("sell_open"):
            pos["sell_open"], pos["sell_open_set"] = flag, today
            log(f"[{tk}] {pos['name']} 매도 신호: {flag}")
    if not active: return
    # 2) 매수
    cd = COOLDOWN.get(tk, 1)
    cool = {c for c, d in t["cooldown"].items() if (dt.date.fromisoformat(today) - dt.date.fromisoformat(d)).days < cd}
    def ok(c):
        return len(t["positions"]) < SLOTS and c["code"] not in cool and c["code"] not in {x["code"] for x in t["positions"]}
    def mark_daytrade():
        pos = t["positions"][-1]; pos["sell_open"], pos["sell_open_set"] = "하루 보유 → 다음날 시가 매도", today
    cands = scr["cands"].get(tk, [])
    if eod:
        if tk in CLOSEBUY and scr["asof"] == today:
            for c in cands:
                if not ok(c): continue
                q = qs.get(c["code"])
                if tk == "UPPER":
                    if not q or not q.get("price") or not q.get("tradable") or not q.get("vol"):
                        exc(st, tk, c["code"], c["name"], "매수 미체결(시세·거래 없음)", "", "다음 후보로", ts); continue
                    exc(st, tk, c["code"], c["name"], "상한가 매수 체결 가정", f"등락률 {q.get('chg') or 0:.1f}%, 실전은 상한가 잔량 때문에 체결 안 될 수 있음", "모의는 종가 체결로 기록", ts)
                elif not buy_check(st, tk, c, q, ts): continue
                if buy(st, tk, c, q["price"], ts, q, "종가 매수"): mark_daytrade()
        return
    if tk in NEXTOPEN and first and fresh:
        for c in cands:
            if not ok(c): continue
            q = qs.get(c["code"])
            if not buy_check(st, tk, c, q, ts): continue
            op = q.get("open") or q["price"]
            if c.get("stop_px") and op <= c["stop_px"]:
                exc(st, tk, c["code"], c["name"], "매수 취소(시가 ≤ 신호 저가)", f"시가 {op:,.0f} ≤ 손절 기준 {c['stop_px']:,.0f}", "다음 후보로", ts); continue
            buy(st, tk, c, op, ts, q, "신호 다음날 시가 매수")
    if tk in STOPBUY and fresh:
        for c in cands[:150]:
            if not ok(c): continue
            q = qs.get(c["code"])
            if not q or not q.get("price") or not q.get("high"): continue
            op = q.get("open") or q["price"]
            if tk == "TURTLE":
                L = c["level"]; hit = q["high"] > L; et = "20일 최고가 돌파 매수"
            else:
                if op <= c["ma5"]: continue
                L = op + 0.5 * c["rng1"]; hit = q["high"] >= L; et = f"변동성 돌파(목표가 {L:,.0f})"
            if not hit or not buy_check(st, tk, c, q, ts): continue
            if buy(st, tk, c, max(op, L), ts, q, et) and tk in DAYTRADE: mark_daytrade()
    if tk == "QUANT" and qpicks:
        picks = {c["code"] for c in qpicks}
        if first and t.get("rebal_month") != today[:7]:
            for pos in list(t["positions"]):
                if pos["code"] in picks or pos.get("pending_sell"): continue
                q = qs.get(pos["code"]) or {}
                sell(st, tk, pos, q.get("open") or pos["last_price"], ts, "월 리밸런싱 제외 → 시가 매도", q or None)
            t["rebal_month"] = today[:7]
            et, at_open = "월 리밸런싱 시가 매수", True
        else:
            et, at_open = "보충매수(리밸런싱 미체결분)", False
        if t.get("rebal_month") == today[:7]:
            for c in qpicks:
                if not ok(c): continue
                q = qs.get(c["code"])
                if not buy_check(st, tk, c, q, ts): continue
                buy(st, tk, c, (q.get("open") or q["price"]) if at_open else q["price"], ts, q, et)
    t["open_day"] = today

def stop_target(st, tk, pos, q, p, ts):
    """손절·목표가는 증권사에 미리 걸어 둔 스톱·지정가 주문처럼 처리:
    지난 확인 이후 새로 찍은 당일 저가·고가로 판단하고, 손절가·목표가에 체결(갭이면 시가에 체결). 매도했으면 True."""
    today = ts[:10]; lo_d, hi_d, op = q.get("low") or p, q.get("high") or p, q.get("open") or p
    new_day = pos.get("seen_date") != today
    prev_lo, prev_hi = (None, None) if new_day else (pos.get("seen_low"), pos.get("seen_high"))
    pos["seen_date"], pos["seen_low"], pos["seen_high"] = today, min(lo_d, prev_lo or lo_d), max(hi_d, prev_hi or hi_d)
    hit_stop = bool(pos.get("stop")) and lo_d <= pos["stop"] and (prev_lo is None or lo_d < prev_lo)
    hit_tgt = bool(pos.get("target")) and hi_d >= pos["target"] and (prev_hi is None or hi_d > prev_hi)
    if hit_stop:      # 손절과 목표가를 같은 구간에 둘 다 찍었으면 보수적으로 손절 먼저
        gap = new_day and op <= pos["stop"]
        fill = op if gap else pos["stop"]
        label = pos.get("stop_label") or "손절 주문 체결"
        sell(st, tk, pos, fill, ts, f"{label} {pos['stop']:,.0f}" + (f" (갭 하락, 시가 {op:,.0f} 체결)" if gap else ""), q); return True
    if hit_tgt:
        gap = new_day and op >= pos["target"]
        fill = op if gap else pos["target"]
        sell(st, tk, pos, fill, ts, f"목표가 주문 체결 {pos['target']:,.0f}" + (f" (갭 상승, 시가 {op:,.0f} 체결)" if gap else ""), q); return True
    return False

def trade_run(st, eod=False):
    now = now_kst(); ts = now.strftime("%Y-%m-%d %H:%M")
    scr = load_screen()
    if scr is None:
        log("스크리닝 결과 없음 → prep 먼저 실행"); return
    if st["start_date"] is None:
        st["start_date"] = now.strftime("%Y-%m-%d")
        st["end_date"] = (now + dt.timedelta(days=EXPERIMENT_DAYS)).strftime("%Y-%m-%d")
    today = now.strftime("%Y-%m-%d")
    def period(t):
        return (t.get("start_date") or st["start_date"]), (t.get("end_date") or st["end_date"])
    live = [k for k in TECH if period(st["techs"][k])[0] <= today]       # 시작일 전인 기법은 건드리지 않음
    held = [p["code"] for t in st["techs"].values() for p in t["positions"]]
    qpicks = (quant_select() if "QUANT" in live and not eod else {}).get("picks", [])
    ncand = lambda k: 150 if k in STOPBUY else 60
    cand_codes = [c["code"] for k in live if k != "QUANT" for c in scr["cands"].get(k, [])[:ncand(k)]] + [c["code"] for c in qpicks]
    qs = quotes(held + cand_codes)
    if not qs:
        exc(st, "-", "-", "-", "시세 조회 실패", "네이버 시세 응답 없음", "이번 실행 건너뜀", ts); return
    idx = index_quotes()
    if st["bench_start"] is None and idx:
        st["bench_start"] = {k: v["price"] for k, v in idx.items()}
    feats = pickle.load(open(os.path.join(DATA, "feats.pkl"), "rb")) if eod else {}
    if eod: check_listing_status(st, ts)
    frac = session_fraction(now)
    for tk in live:
        t = st["techs"][tk]
        active = today <= period(t)[1]
        if t.get("bench_start") is None and idx:
            t["bench_start"] = st["bench_start"] if tk not in NEW_KEYS else {k: v["price"] for k, v in idx.items()}
        if tk in NEW_KEYS:
            new_tech_run(st, tk, t, qs, feats, scr, qpicks, ts, eod, active); continue
        # 1) 보유 종목 점검 (우선순위: 매도 대기 > 손절 > 목표가 > 이동평균 이탈)
        for pos in list(t["positions"]):
            q = qs.get(pos["code"])
            if not q or not q["price"]:
                exc(st, tk, pos["code"], pos["name"], "시세 조회 실패", "보유 종목 시세 없음", "이번 실행 매매 보류, 평가는 마지막 가격", ts); continue
            p = q["price"]; pos["last_price"] = p
            if not active: continue
            if pos.get("pending_sell"):
                sell(st, tk, pos, p, ts, pos["pending_sell"], q)
                continue
            if stop_target(st, tk, pos, q, p, ts): continue
            if tk == "MINERVINI" and p >= pos["entry_price"]*1.16 and pos["stop"] < pos["entry_price"]:
                pos["stop"] = pos["entry_price"]; log(f"[{tk}] {pos['name']} 손절선 본전으로 상향")
            if pos.get("want_qty") and not eod:
                top_up(st, tk, pos, q, ts)
            if eod:
                f = feats.get(pos["code"])
                if pos["entry_ts"][:10] < now.strftime("%Y-%m-%d"):
                    pos["days_held"] = pos.get("days_held", 0) + 1
                pos["want_qty"] = None          # 장 마감: 남은 매수 잔량 취소
                if f is None:
                    exc(st, tk, pos["code"], pos["name"], "데이터 누락", "종가 정산용 일봉 지표 없음", "이동평균 규칙 건너뜀, 손절·목표가만 적용", ts); continue
                rule = {"MINERVINI": ("ma50", "50일선"), "QULLA": ("ma10", "10일선"), "PULLBACK": ("ma10", "10일선"), "MA": ("ma20", "20일선")}.get(tk)
                if rule and pos["days_held"] >= 1 and p < f[rule[0]]:
                    sell(st, tk, pos, p, ts, f"종가 {p:,.0f} < {rule[1]} {f[rule[0]]:,.0f}", q); continue
                if tk == "QULLA" and pos["days_held"] >= 3 and p > pos["entry_price"] and pos["stop"] < pos["entry_price"]:
                    pos["stop"] = pos["entry_price"]
                if tk == "DARVAS" and p > pos["entry_price"]:
                    pos["stop"] = max(pos["stop"], f["lo10"])
        # 2) 빈 자리 채우기 (장중만)
        if eod or not active: continue
        held_codes = {p["code"] for p in t["positions"]}
        cool = {c for c, d in t["cooldown"].items() if (now.date() - dt.date.fromisoformat(d)).days < COOLDOWN_DAYS}
        trig, setup, relaxed = [], [], []
        for c in scr["cands"][tk]:
            if c["code"] in held_codes or c["code"] in cool: continue
            q = qs.get(c["code"])
            if not q or not q.get("price"): continue
            p = q["price"]
            if not (c["lo"] <= p <= c["hi"]): continue
            if c.get("relaxed"):
                relaxed.append((c, q)); continue
            if c["breakout"] and p >= c["pivot"]:
                if c.get("need_vol") and (q["vol"] or 0) < 1.4 * c["vol50"] * frac:
                    setup.append((c, q)); continue
                trig.append((c, q))
            elif c["breakout"]:
                setup.append((c, q))
            else:
                trig.append((c, q))
        order = [(x, "돌파확인" if x[0]["breakout"] else "매수구간 진입") for x in trig] + \
                [(x, "보충매수(셋업, 돌파 전)") for x in setup] + [(x, "보충매수(완화 조건)") for x in relaxed]
        for (c, q), et in order:
            if len(t["positions"]) >= SLOTS: break
            if c["code"] in {p["code"] for p in t["positions"]}: continue
            if not buy_check(st, tk, c, q, ts): continue
            buy(st, tk, c, q["price"], ts, q, et)
        if len(t["positions"]) < SLOTS:
            exc(st, tk, "-", "-", "후보 부족", f"보유 {len(t['positions'])}/{SLOTS}종목, 매수 구간 안 후보 없음", "빈 자리는 현금 유지, 30분 뒤 재시도", ts)
    # 스냅샷
    snap = dict(ts=ts, eod=eod, kospi=idx.get("KOSPI", {}).get("price"), kosdaq=idx.get("KOSDAQ", {}).get("price"))
    for tk, t in st["techs"].items():
        snap[tk] = t["cash"] + sum(p["qty"] * p["last_price"] for p in t["positions"])
    st["snapshots"].append(snap)

# ----------------------------------------------------------------- 엑셀
def build_xlsx(st):
    from xlsx_report import build
    scr = load_screen()
    path = build(st, scr, TECHS, RULES, dict(CAPITAL=CAPITAL, PER_STOCK=PER_STOCK, SLOTS=SLOTS, COMMISSION=COMMISSION,
                 SELL_TAX=SELL_TAX, MIN_AMOUNT20=MIN_AMOUNT20, EXC_RULES=EXC_RULES, COOLDOWN_DAYS=COOLDOWN_DAYS, EXPERIMENT_DAYS=EXPERIMENT_DAYS),
                 XLSX, LOG)
    log(f"엑셀 저장: {path}")

# ----------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--mode", default="auto"); a = ap.parse_args()
    st = load_state(); mode = a.mode; now = now_kst()
    if mode == "auto":
        hm = now.hour*100 + now.minute
        if now.weekday() >= 5: mode = "report"
        elif 800 <= hm < 900: mode = "prep"
        elif 900 <= hm < 1530: mode = "trade"
        elif 1530 <= hm < 1800: mode = "eod"
        else: mode = "report"
        if mode in ("trade", "eod"):
            iq = index_quotes().get("KOSPI", {})
            traded_today = (iq.get("traded_at") or "")[:10] == now.strftime("%Y-%m-%d")
            if mode == "trade" and iq.get("status") != "OPEN":
                log(f"장 열림 아님(상태 {iq.get('status')}) → 거래 건너뜀"); mode = "skip"
            if mode == "eod" and (not traded_today or any(s["eod"] and s["ts"][:10] == now.strftime("%Y-%m-%d") for s in st["snapshots"])):
                mode = "skip"
        if mode == "prep":
            scr = load_screen()
            if scr and scr["created"][:10] == now.strftime("%Y-%m-%d"):
                mode = "skip"
    log(f"실행 모드: {mode}")
    try:
        if mode == "prep":
            refresh_daily()
            if now.strftime("%Y-%m-%d") >= TECH["QUANT"]["start"]:
                try: quant_select()
                except Exception: log("소형 가치 퀀트 선정 실패(장중에 재시도): " + traceback.format_exc())
            screen(*load_daily())
        elif mode == "trade":
            scr = load_screen()
            if scr is None or scr["created"][:10] < (now - dt.timedelta(days=4)).strftime("%Y-%m-%d") or \
                    (scr["asof"] < (now - dt.timedelta(days=4)).strftime("%Y-%m-%d")):   # 장전 준비가 빠졌으면 여기서 보충
                refresh_daily(); screen(*load_daily())
            trade_run(st)
        elif mode == "eod":
            refresh_daily()
            prices, lst = load_daily()
            if str(max(v.index[-1] for v in prices.values()).date()) < now.strftime("%Y-%m-%d"):
                log("오늘 일봉이 아직 반영 안 됨 → 다음 실행(16:01)에서 종가 정산"); return
            screen(prices, lst)       # 오늘 종가 기준 지표(feats) + 내일 후보
            trade_run(st, eod=True)
        elif mode == "screen":
            screen(*load_daily())
        elif mode == "check":          # 시세 API 연결 점검 (매매 없음)
            q = quotes(["005930", "000660"]); iq = index_quotes()
            log("시세 점검: " + ", ".join(f"{k} {v['price']:,.0f}" for k, v in q.items()) + " / " +
                ", ".join(f"{k} {v['price']:,.2f}" for k, v in iq.items()))
            return
        if mode != "skip":
            save_state(st); build_xlsx(st)
    except Exception:
        log("오류:\n" + traceback.format_exc()); save_state(st); raise

if __name__ == "__main__":
    main()
