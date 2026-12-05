"""코스피·코스닥 전 종목 1년+ 일봉 수집 (FinanceDataReader). 결과: data/prices.pkl, data/listing.pkl"""
import os, pickle, datetime as dt
from concurrent.futures import ThreadPoolExecutor
import FinanceDataReader as fdr

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
os.makedirs(DATA, exist_ok=True)

lst = fdr.StockListing("KRX")
lst = lst[lst["Market"].isin(["KOSPI", "KOSDAQ", "KOSDAQ GLOBAL"])]
lst = lst[lst["Code"].str.endswith("0")]                      # 우선주 제외
lst = lst[~lst["Name"].str.contains("스팩|리츠|REIT", regex=True)]
lst = lst[~lst["Dept"].fillna("").str.contains("관리|투자주의환기")]
lst = lst[lst["Marcap"] >= 500e8]                             # 시총 500억 미만 제외 (초소형주)
print("universe", len(lst))

start = (dt.date.today() - dt.timedelta(days=420)).isoformat()

def get(code):
    for _ in range(3):
        try:
            df = fdr.DataReader(code, start)
            if len(df):
                return code, df
        except Exception:
            pass
    return code, None

with ThreadPoolExecutor(12) as ex:
    res = dict(ex.map(get, lst["Code"].tolist()))
prices = {k: v for k, v in res.items() if v is not None}
print("fetched", len(prices), "failed", len(res) - len(prices))
idx = {n: fdr.DataReader(s, start) for n, s in [("KOSPI", "KS11"), ("KOSDAQ", "KQ11")]}
pickle.dump(prices, open(os.path.join(DATA, "prices.pkl"), "wb"))
pickle.dump(lst, open(os.path.join(DATA, "listing.pkl"), "wb"))
pickle.dump(idx, open(os.path.join(DATA, "index.pkl"), "wb"))
