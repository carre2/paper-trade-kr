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
]
TECH = {t["key"]: t for t in TECHS}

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
        return json.load(open(STATE, encoding="utf-8"))
    st = dict(created=now_kst().isoformat(), start_date=None, end_date=None, bench_start=None,
              techs={k: dict(cash=CAPITAL, positions=[], trades=[], cooldown={}) for k in TECH},
              snapshots=[])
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
def refresh_daily(full=False):
    import FinanceDataReader as fdr
    ppath, lpath, ipath = (os.path.join(DATA, f) for f in ("prices.pkl", "listing.pkl", "index.pkl"))
    lst = fdr.StockListing("KRX")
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
    return f

def screen(prices, lst):
    names = lst.set_index("Code")[["Name", "Market"]].to_dict("index")
    feats = {}
    for code, df in prices.items():
        try:
            f = features(df)
        except Exception:
            f = None
        if f and f["amt20"] >= MIN_AMOUNT20 and f["close"] <= PER_STOCK and code in names:
            feats[code] = f
    rs = pd.Series({k: f["rs_raw"] for k, f in feats.items()}).dropna().rank(pct=True) * 99
    last_date = max(f["date"] for f in feats.values())
    feats = {k: f for k, f in feats.items() if f["date"] == last_date}   # 거래정지 등 최신 봉 없는 종목 제외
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
    for k in res:
        res[k].sort(key=lambda d: -d["score"])
    out = dict(asof=str(last_date.date()), universe=len(prices), liquid=len(feats), cands=res,
               created=now_kst().isoformat())
    pickle.dump(out, open(os.path.join(DATA, "screen.pkl"), "wb"))
    pickle.dump({k: dict(ma10=f["ma10"], ma20=f["ma20"], ma50=f["ma50"], lo10=f["lo10"], close=f["close"], date=str(f["date"].date()))
                 for k, f in feats.items()}, open(os.path.join(DATA, "feats.pkl"), "wb"))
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
    else: s = price*0.93
    return s

TARGET = {"ONEIL": 1.20, "PULLBACK": 1.15}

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
               want_qty=want if qty < want else None, zone=[cand["lo"], cand["hi"]])
    t["positions"].append(pos)
    t["trades"].append(dict(ts=ts, side="매수" + ("(부분)" if qty < want else ""), code=pos["code"], name=pos["name"], price=price, qty=qty,
                            amount=gross, fee=fee, pnl=None, ret=None, reason=f"{entry_type}: {cand['reason']}",
                            entry_ts=ts, entry_price=price))
    log(f"[{tk}] 매수 {pos['name']} {qty}주 @{price:,.0f} ({entry_type})")
    if qty < want:
        exc(st, tk, pos["code"], pos["name"], "매수 부분 체결", f"{qty}/{want}주 체결 (거래량 10% 한도)", "잔량은 다음 실행에 매수 구간이면 추가 체결", ts)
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

def trade_run(st, eod=False):
    now = now_kst(); ts = now.strftime("%Y-%m-%d %H:%M")
    scr = load_screen()
    if scr is None:
        log("스크리닝 결과 없음 → prep 먼저 실행"); return
    if st["start_date"] is None:
        st["start_date"] = now.strftime("%Y-%m-%d")
        st["end_date"] = (now + dt.timedelta(days=EXPERIMENT_DAYS)).strftime("%Y-%m-%d")
    active = now.strftime("%Y-%m-%d") <= st["end_date"]
    held = [p["code"] for t in st["techs"].values() for p in t["positions"]]
    cand_codes = [c["code"] for k in TECH for c in scr["cands"][k][:60]]
    qs = quotes(held + cand_codes)
    if not qs:
        exc(st, "-", "-", "-", "시세 조회 실패", "네이버 시세 응답 없음", "이번 실행 건너뜀", ts); return
    idx = index_quotes()
    if st["bench_start"] is None and idx:
        st["bench_start"] = {k: v["price"] for k, v in idx.items()}
    feats = pickle.load(open(os.path.join(DATA, "feats.pkl"), "rb")) if eod else {}
    if eod: check_listing_status(st, ts)
    frac = session_fraction(now)
    for tk in TECH:
        t = st["techs"][tk]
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
            # 손절·목표가는 증권사에 미리 걸어 둔 스톱·지정가 주문처럼 처리:
            # 지난 확인 이후 새로 찍은 당일 저가·고가로 판단하고, 손절가·목표가에 체결(갭이면 시가에 체결)
            today = ts[:10]; lo_d, hi_d, op = q.get("low") or p, q.get("high") or p, q.get("open") or p
            new_day = pos.get("seen_date") != today
            prev_lo, prev_hi = (None, None) if new_day else (pos.get("seen_low"), pos.get("seen_high"))
            pos["seen_date"], pos["seen_low"], pos["seen_high"] = today, min(lo_d, prev_lo or lo_d), max(hi_d, prev_hi or hi_d)
            hit_stop = lo_d <= pos["stop"] and (prev_lo is None or lo_d < prev_lo)
            hit_tgt = bool(pos.get("target")) and hi_d >= pos["target"] and (prev_hi is None or hi_d > prev_hi)
            if hit_stop:      # 손절과 목표가를 같은 구간에 둘 다 찍었으면 보수적으로 손절 먼저
                gap = new_day and op <= pos["stop"]
                fill = op if gap else pos["stop"]
                sell(st, tk, pos, fill, ts, f"손절 주문 체결 {pos['stop']:,.0f}" + (f" (갭 하락, 시가 {op:,.0f} 체결)" if gap else ""), q); continue
            if hit_tgt:
                gap = new_day and op >= pos["target"]
                fill = op if gap else pos["target"]
                sell(st, tk, pos, fill, ts, f"목표가 주문 체결 {pos['target']:,.0f}" + (f" (갭 상승, 시가 {op:,.0f} 체결)" if gap else ""), q); continue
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
            refresh_daily(); screen(*load_daily())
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
