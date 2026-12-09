# -*- coding: utf-8 -*-
"""state.json → 엑셀 리포트. paper_trader.py 가 매 실행마다 호출 (값은 엔진이 계산해 기록)."""
import os, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Reference

F = "Arial"
H_FILL = PatternFill("solid", fgColor="1F3864")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
EST_FONT = Font(name=F, size=9, italic=True, color="7F6000")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WON, PCT, QTY = '#,##0;[Red]-#,##0;"-"', '0.00%;[Red]-0.00%;"-"', '#,##0'

DISCLAIMER = ("※ 이 파일은 매매기법의 효과를 보기 위한 모의매매 실험 기록입니다. 실제 주문·계좌 연결은 없으며, "
              "투자 조언이나 종목 추천이 아닙니다. 과거·모의 성과는 미래 수익을 보장하지 않습니다.")

def hdr(ws, r, cols, c0=1):
    for i, h in enumerate(cols):
        c = ws.cell(r, c0+i, h); c.font = Font(name=F, bold=True, color="FFFFFF", size=10)
        c.fill = H_FILL; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); c.border = BOX

def put(ws, r, c, v, fmt=None, bold=False, color=None, wrap=False, fill=None, size=10):
    cell = ws.cell(r, c, v); cell.font = Font(name=F, bold=bold, color=color, size=size)
    if fmt: cell.number_format = fmt
    if wrap: cell.alignment = Alignment(wrap_text=True, vertical="top")
    if fill: cell.fill = fill
    cell.border = BOX
    return cell

def title(ws, text, sub=None):
    ws.cell(1, 1, text).font = Font(name=F, bold=True, size=14, color="1F3864")
    ws.cell(2, 1, DISCLAIMER).font = Font(name=F, size=9, color="C00000")
    if sub: ws.cell(3, 1, sub).font = Font(name=F, size=9, color="595959")

def widths(ws, w):
    for i, x in enumerate(w, 1): ws.column_dimensions[get_column_letter(i)].width = x

def tech_stats(t, cap):
    eq = t["cash"] + sum(p["qty"]*p["last_price"] for p in t["positions"])
    sells = [x for x in t["trades"] if x["side"].startswith("매도")]
    wins = [x for x in sells if x["pnl"] > 0]; losses = [x for x in sells if x["pnl"] <= 0]
    unreal = sum(p["qty"]*p["last_price"] - p["cost_basis"] for p in t["positions"])
    return dict(eq=eq, ret=eq/cap-1, realized=sum(x["pnl"] for x in sells), unreal=unreal, n_pos=len(t["positions"]),
                cash=t["cash"], n_buy=sum(1 for x in t["trades"] if x["side"].startswith("매수")), n_sell=len(sells),
                win=len(wins)/len(sells) if sells else None,
                avg_w=sum(x["ret"] for x in wins)/len(wins) if wins else None,
                avg_l=sum(x["ret"] for x in losses)/len(losses) if losses else None,
                fees=sum(x["fee"] for x in t["trades"]))

def build(st, scr, TECHS, RULES, cfg, path, logpath):
    wb = Workbook()
    cap = cfg["CAPITAL"]
    snaps = st["snapshots"]
    last = snaps[-1] if snaps else None
    bs = st.get("bench_start") or {}
    upd = dt.datetime.now(dt.timezone(dt.timedelta(hours=9))).strftime("%Y-%m-%d %H:%M")

    # ---------------- 1. 종합
    ws = wb.active; ws.title = "종합"
    title(ws, f"기법별 모의매매 종합 ({len(TECHS)}개 기법 · 기법당 자본금 1,000만원 · 종목당 100만원 · 최대 10종목)",
          f"최종 갱신 {upd} KST · 실험기간 {st.get('start_date') or '첫 장중 실행 시 시작'} ~ {st.get('end_date') or '시작일+31일'} · "
          f"시세: 네이버 금융 실시간 시세(장중 30분 간격), 일봉: FinanceDataReader · 스크리닝 기준일 {scr['asof'] if scr else '-'}")
    r = 5
    cols = ["기법", "증빙등급", "시작자본(원)", "현재평가액(원)", "수익률", "KOSPI 대비(%p)", "KOSDAQ 대비(%p)",
            "실현손익(원)", "미실현손익(원)", "보유종목", "현금(원)", "매수", "매도", "승률", "평균 수익(이긴 매매)", "평균 손실(진 매매)", "수수료·세금(원)", "운용 시작일"]
    hdr(ws, r, cols)
    kret = (last["kospi"]/bs["KOSPI"]-1) if last and bs.get("KOSPI") and last.get("kospi") else None
    qret = (last["kosdaq"]/bs["KOSDAQ"]-1) if last and bs.get("KOSDAQ") and last.get("kosdaq") else None
    rank = []
    for i, T in enumerate(TECHS):
        t_ = st["techs"][T["key"]]; s = tech_stats(t_, cap); rr = r+1+i
        tb = t_.get("bench_start") or (bs if not T.get("start") else {})
        kret = (last["kospi"]/tb["KOSPI"]-1) if last and tb.get("KOSPI") and last.get("kospi") else None
        qret = (last["kosdaq"]/tb["KOSDAQ"]-1) if last and tb.get("KOSDAQ") and last.get("kosdaq") else None
        started = bool(t_.get("bench_start") or not T.get("start"))
        if started: rank.append((s["ret"], T["name"]))
        vals = [T["name"], T["grade"], cap, s["eq"], s["ret"],
                (s["ret"]-kret)*100 if kret is not None else None, (s["ret"]-qret)*100 if qret is not None else None,
                s["realized"], s["unreal"], s["n_pos"], s["cash"], s["n_buy"], s["n_sell"], s["win"], s["avg_w"], s["avg_l"], s["fees"], t_.get("start_date") or st.get("start_date") or T.get("start")]
        fm = [None, None, WON, WON, PCT, '0.00;[Red]-0.00', '0.00;[Red]-0.00', WON, WON, QTY, WON, QTY, QTY, PCT, PCT, PCT, WON, None]
        for j, (v, f) in enumerate(zip(vals, fm)):
            put(ws, rr, j+1, v, f, bold=(j == 0))
    kret = (last["kospi"]/bs["KOSPI"]-1) if last and bs.get("KOSPI") and last.get("kospi") else None
    qret = (last["kosdaq"]/bs["KOSDAQ"]-1) if last and bs.get("KOSDAQ") and last.get("kosdaq") else None
    rr = r + len(TECHS) + 1
    for nm, rt, st0, cur in [("KOSPI 지수 (벤치마크)", kret, bs.get("KOSPI"), last and last.get("kospi")),
                             ("KOSDAQ 지수 (벤치마크)", qret, bs.get("KOSDAQ"), last and last.get("kosdaq"))]:
        put(ws, rr, 1, nm, bold=True, fill=SUB_FILL); put(ws, rr, 2, "-", fill=SUB_FILL)
        put(ws, rr, 3, st0, '#,##0.00', fill=SUB_FILL); put(ws, rr, 4, cur, '#,##0.00', fill=SUB_FILL)
        put(ws, rr, 5, rt, PCT, fill=SUB_FILL)
        for j in range(6, 19): put(ws, rr, j, None, fill=SUB_FILL)
        rr += 1
    ws.cell(rr, 1, "벤치마크 행은 기존 6개 기법 시작 시점(12/7) 대비입니다. 각 기법의 KOSPI·KOSDAQ 대비 칸은 그 기법의 운용 시작 시점 지수와 비교합니다. "
                   "12/9에 추가된 10개 기법은 시작 전까지 1,000만원 현금으로 표시됩니다.").font = EST_FONT
    rr += 2
    ws.cell(rr, 1, "읽는 법").font = Font(name=F, bold=True, size=11); rr += 1
    notes = [
        "· 기법마다 독립된 가상 계좌(1,000만원)로 운용합니다. 종목당 100만원어치(정수 주식 수)를 사고, 매도로 빈 자리가 생기면 같은 기법의 다음 후보를 사서 10종목을 유지합니다.",
        "· 평일 09:01~15:01 사이 30분마다 현재가를 확인해 손절·목표가를 점검하고 빈 자리를 채웁니다. 15:35에는 종가 기준 청산 규칙(이동평균선 이탈 등)을 적용하고 다음날 후보를 다시 고릅니다.",
        "· 손절·목표가는 미리 걸어 둔 주문처럼 당일 저가·고가로 판단해 손절가·목표가에 체결합니다(갭이면 시가). 그 밖의 매수·매도(이동평균 이탈 등)는 확인 시점 현재가로 체결됐다고 가정합니다 [추정 가정].",
        f"· 비용: 매수·매도 수수료 {cfg['COMMISSION']*100:.3f}% [추정], 매도 시 증권거래세 {cfg['SELL_TAX']*100:.2f}%(2026년 세율). 슬리피지는 반영하지 않았습니다.",
        "· 엄격한 기법 조건을 통과한 종목이 10개 미만이면 '[완화]' 조건 종목으로 채웁니다. 기법 탭의 '매수 구분' 열에서 어떤 근거로 샀는지 확인할 수 있습니다.",
        "· 기울임·[추정] 표시는 원 기법을 숫자 규칙으로 옮기면서 제가 정한 근사치입니다. 자세한 규칙은 '기법·규칙' 탭에 있습니다.",
    ]
    for n in notes:
        ws.cell(rr, 1, n).font = Font(name=F, size=10); rr += 1
    if rank and snaps:
        rr += 1
        best = max(rank)
        ws.cell(rr, 1, f"현재 1위: {best[1]} ({best[0]*100:+.2f}%)").font = Font(name=F, bold=True, size=11, color="1F3864")
    widths(ws, [34, 9, 14, 15, 10, 11, 11, 13, 13, 9, 13, 7, 7, 8, 12, 12, 13, 12])
    ws.freeze_panes = "B6"
    chart_anchor = f"A{rr+3}"

    # ---------------- 2. 기법·규칙
    ws2 = wb.create_sheet("기법·규칙")
    title(ws2, "기법 선정 근거와 숫자로 옮긴 매매 규칙", "근거 자료: 'SNS 유행 주식 매매기법 정리', '유명 투자자 매매기법 정리' 조사 문서 (같은 폴더의 docx)")
    hdr(ws2, 5, ["기법", "증빙등급", "증빙 내용", "스크리닝 조건", "매수 규칙", "매도·손절 규칙", "추정·단순화한 부분"])
    for i, T in enumerate(TECHS):
        R = RULES[T["key"]]; rr = 6+i
        entry = R["entry"] + (" 엄격 조건 후보가 모자라면 [완화] 조건 후보로 보충." if T["key"] in ("MINERVINI", "ONEIL", "QULLA", "DARVAS") else "")
        for j, v in enumerate([T["name"], T["grade"], T["grade_note"], R["screen"], entry, R["exit"], R["est"]]):
            put(ws2, rr, j+1, v, wrap=True, bold=(j == 0), fill=WARN_FILL if j == 6 else None)
        ws2.row_dimensions[rr].height = 150
    rr = 7 + len(TECHS)
    extra = ["증빙등급: A = 제3자 공식 기록(대회·공시), B = 본인 공개·인터뷰만, C = 증빙 부족·논란 (조사 문서 기준).",
             "12/9부터 추가한 10개 기법(터틀~소형 가치 퀀트)은 신호가 날 때만 사므로 10종목이 다 안 찰 수 있습니다(빈 자리는 현금). 신호가 10개보다 많으면 거래대금 큰 순으로 삽니다.",
             "'다음날 시가 매수·매도'는 그날 첫 장중 확인(09:07) 때 시가로, '종가 매수'는 15:37 종가 정산 때 확정 종가로 체결했다고 기록합니다.",
             f"공통 조건: 코스피·코스닥 보통주 중 시가총액 500억원 이상, 20일 평균 거래대금 {cfg['MIN_AMOUNT20']/1e8:.0f}억원 이상, 주가 100만원 이하. 스팩·리츠·관리종목·우선주 제외.",
             f"기존 6개 기법은 매도한 종목을 {cfg['COOLDOWN_DAYS']}일간 다시 사지 않습니다(추가 10개 기법은 같은 날만 재매수 금지, 하루짜리 기법은 제한 없음). 상한가 근처(+29% 이상) 종목과 거래정지 종목은 사지 않습니다.",
             "실험 기간(시작일부터 31일)이 끝나면 신규 매수·매도를 멈추고 평가만 계속합니다."]
    for e in extra:
        ws2.cell(rr, 1, e).font = Font(name=F, size=10); rr += 1
    rr += 1
    ws2.cell(rr, 1, "매매 예외 상황 처리 규칙 (모든 기법 공통)").font = Font(name=F, bold=True, size=11); rr += 1
    hdr(ws2, rr, ["상황", "처리 방법"]); rr += 1
    for k, v in cfg.get("EXC_RULES", []):
        put(ws2, rr, 1, k, bold=True); put(ws2, rr, 2, v, wrap=True)
        ws2.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
        ws2.row_dimensions[rr].height = 32; rr += 1
    ws2.cell(rr, 1, "호가 잔량 데이터가 없어, 상한가·하한가는 등락률 ±29.5%로, 체결 가능 물량은 당일 누적 거래량의 10%로 근사합니다 [추정].").font = EST_FONT
    widths(ws2, [26, 8, 30, 55, 45, 45, 40])

    # ---------------- 3. 기법별 탭
    for T in TECHS:
        t = st["techs"][T["key"]]; s = tech_stats(t, cap)
        w = wb.create_sheet(T["tab"])
        title(w, f"{T['name']} — 모의매매", f"증빙 {T['grade']}: {T['grade_note']} · 최종 갱신 {upd}")
        kv = [("현재평가액", s["eq"], WON), ("수익률", s["ret"], PCT), ("현금", s["cash"], WON), ("보유 종목 수", s["n_pos"], QTY),
              ("실현손익", s["realized"], WON), ("미실현손익", s["unreal"], WON), ("승률", s["win"], PCT)]
        for j, (k, v, f) in enumerate(kv):
            put(w, 5, j+1, k, bold=True, fill=SUB_FILL); put(w, 6, j+1, v, f, bold=True)
        r0 = 8
        w.cell(r0, 1, "① 보유 종목 (매매일지 중 현재 보유분)").font = Font(name=F, bold=True, size=11)
        hcols = ["종목명", "코드", "시장", "매수일시", "매수가", "수량", "매수금액", "손절가", "목표가", "현재가", "평가금액", "평가손익", "수익률", "손절까지", "매수 구분", "선정 근거"]
        hdr(w, r0+1, hcols)
        rr = r0+2
        if not t["positions"]:
            w.cell(rr, 1, "보유 종목 없음 — 첫 장중 실행(평일 09:01)부터 아래 ② 후보 순서대로 매수합니다.").font = EST_FONT; rr += 1
        for p in t["positions"]:
            vals = [p["name"], p["code"], p["market"], p["entry_ts"], p["entry_price"], p["qty"], p["cost_basis"], p["stop"] or None, p.get("target"),
                    p["last_price"], p["qty"]*p["last_price"], f"=K{rr}-G{rr}", f"=IF(G{rr}=0,0,K{rr}/G{rr}-1)",
                    (p["stop"]/p["last_price"]-1) if p["stop"] else None,
                    (f"⏰ {p['sell_open']} / " if p.get("sell_open") else "") + (f"⚠ 매도 대기: {p['pending_sell']} / " if p.get("pending_sell") else "") +
                    (f"매수 잔량 {p['want_qty']-p['qty']}주 대기 / " if p.get("want_qty") else "") + p["entry_type"], p["reason"]]
            fm = [None, None, None, None, WON, QTY, WON, WON, WON, WON, WON, WON, PCT, PCT, None, None]
            for j, (v, f) in enumerate(zip(vals, fm)): put(w, rr, j+1, v, f)
            rr += 1
        # 합계 (엑셀 수식)
        r1, r2 = r0+2, rr-1
        if t["positions"]:
            tot = rr
            put(w, tot, 1, "보유종목 합계", bold=True, fill=SUB_FILL)
            for col in range(2, 17): put(w, tot, col, None, fill=SUB_FILL)
            for col in ("G", "K", "L"):
                put(w, tot, ord(col)-64, f"=SUM({col}{r1}:{col}{r2})", WON, bold=True, fill=SUB_FILL)
            put(w, tot, 13, f"=IF(G{tot}=0,0,K{tot}/G{tot}-1)", PCT, bold=True, fill=SUB_FILL)
            put(w, tot+1, 1, "현금", bold=True); put(w, tot+1, 11, t["cash"], WON, bold=True)
            put(w, tot+2, 1, "총 평가액 (보유+현금)", bold=True, fill=SUB_FILL)
            put(w, tot+2, 7, cap, WON, bold=True, fill=SUB_FILL)
            put(w, tot+2, 11, f"=K{tot}+K{tot+1}", WON, bold=True, fill=SUB_FILL)
            put(w, tot+2, 12, f"=K{tot+2}-G{tot+2}", WON, bold=True, fill=SUB_FILL)
            put(w, tot+2, 13, f"=IF(G{tot+2}=0,0,K{tot+2}/G{tot+2}-1)", PCT, bold=True, fill=SUB_FILL)
            w.cell(tot+3, 1, "총 평가액 행의 매수금액 칸은 시작 자본금(1,000만원)입니다.").font = EST_FONT
            rr = tot + 4
        rr += 1
        w.cell(rr, 1, f"② 다음 매수 후보 (스크리닝 기준일 {scr['asof'] if scr else '-'} 종가, {'거래대금순' if T.get('start') else '점수순'} 상위 15)").font = Font(name=F, bold=True, size=11); rr += 1
        hdr(w, rr, ["종목명", "코드", "시장", "기준일 종가", "피벗·기준선(돌파가·손절 기준)", "매수구간 하단", "매수구간 상단", "RS", "20일 평균 거래대금(억)", "구분", "선정 근거"]); rr += 1
        held = {p["code"] for p in t["positions"]}
        cands = [c for c in (scr["cands"][T["key"]] if scr else []) if c["code"] not in held][:15]
        if not cands:
            w.cell(rr, 1, "조건을 통과한 후보 없음 (시장 조정기에는 추세·돌파 기법 후보가 줄어듭니다).").font = EST_FONT; rr += 1
        for c in cands:
            new = bool(T.get("start"))
            lvl = c.get("pivot") or c.get("level") or c.get("stop_px")
            kind = ("돌파 매수 주문 대기" if "level" in c or "rng1" in c else "종가 매수 신호" if T["key"] in ("CLOSE", "UPPER")
                    else "월 리밸런싱 대상" if T["key"] == "QUANT" else "다음날 시가 매수 신호") if new else                    ("완화 조건" if c.get("relaxed") else ("돌파 대기" if c["breakout"] else "매수구간"))
            vals = [c["name"], c["code"], c["market"], c["close"], lvl, None if new else c["lo"], None if new else c["hi"], c.get("rs"),
                    c["amt20"]/1e8, kind, c["reason"]]
            fm = [None, None, None, WON, WON, WON, WON, '0', '#,##0', None, None]
            for j, (v, f) in enumerate(zip(vals, fm)): put(w, rr, j+1, v, f)
            rr += 1
        rr += 1
        w.cell(rr, 1, "③ 매매일지 (매수·매도 전체, 최신순)").font = Font(name=F, bold=True, size=11); rr += 1
        hdr(w, rr, ["일시", "구분", "종목명", "코드", "체결가(가정)", "수량", "금액", "수수료·세금", "실현손익", "수익률", "매수가", "매수일시", "사유"]); rr += 1
        if not t["trades"]:
            w.cell(rr, 1, "아직 매매 없음").font = EST_FONT
        for x in reversed(t["trades"]):
            vals = [x["ts"], x["side"], x["name"], x["code"], x["price"], x["qty"], x["amount"], x["fee"], x["pnl"], x["ret"],
                    x["entry_price"], x["entry_ts"], x["reason"]]
            fm = [None, None, None, None, WON, QTY, WON, WON, WON, PCT, WON, None, None]
            for j, (v, f) in enumerate(zip(vals, fm)):
                put(w, rr, j+1, v, f, color=("C00000" if x["side"].startswith("매수") else "1F4E79") if j == 1 else None)
            rr += 1
        widths(w, [16, 9, 9, 17, 12, 9, 13, 12, 12, 12, 13, 12, 10, 10, 20, 70])
        w.freeze_panes = "A5"

    # ---------------- 일별 수익률 (종합 바로 뒤 탭)
    wr = wb.create_sheet("일별 수익률", 1)
    title(wr, "기법별 일별 수익률과 누적 수익률",
          "일별 = 그날 마지막 확인 평가액 ÷ 전날 종가 정산 평가액 - 1 (첫날은 시작자본 1,000만원 대비). 누적 = 평가액 ÷ 1,000만원 - 1. "
          "오늘이 아직 장중이면 마지막 30분 확인 시점 기준입니다.")
    dmap = {}
    for s in snaps: dmap[s["ts"][:10]] = s
    dlist = sorted(dmap)
    starts = {T["key"]: (st["techs"][T["key"]].get("start_date") or st.get("start_date") or "") for T in TECHS}
    def daily_ret(key, i):
        d = dlist[i]
        if d < starts[key] or not dmap[d].get(key): return None
        prev = next((dmap[dlist[j]].get(key) for j in range(i-1, -1, -1) if dlist[j] >= starts[key]), None) or cap
        return dmap[d][key] / prev - 1
    def idx_ret(k, i):
        cur = dmap[dlist[i]].get(k); prev = dmap[dlist[i-1]].get(k) if i > 0 else bs.get(k.upper())
        return cur / prev - 1 if cur and prev else None
    labels = [T["tab"] for T in TECHS] + ["KOSPI", "KOSDAQ"]
    r = 5
    wr.cell(r, 1, "① 일별 수익률 (그날 하루 동안의 변화)").font = Font(name=F, bold=True, size=11); r += 1
    hdr(wr, r, ["날짜"] + labels); r += 1
    r_first = r
    for i, d in enumerate(dlist):
        tag = "" if dmap[d]["eod"] else " (장중)"
        put(wr, r, 1, d + tag, bold=True)
        for j, T in enumerate(TECHS):
            v = daily_ret(T["key"], i)
            put(wr, r, 2+j, v if v is not None else "시작 전", PCT, color=None if v is None or v >= 0 else "C00000")
        put(wr, r, 2+len(TECHS), idx_ret("kospi", i), PCT); put(wr, r, 3+len(TECHS), idx_ret("kosdaq", i), PCT)
        r += 1
    # 합계(누적) 행
    put(wr, r, 1, "합계 (누적 수익률)", bold=True, fill=SUB_FILL)
    for j, T in enumerate(TECHS):
        eq = tech_stats(st["techs"][T["key"]], cap)["eq"]
        put(wr, r, 2+j, eq/cap-1, PCT, bold=True, fill=SUB_FILL)
    for j, k in enumerate(["kospi", "kosdaq"]):
        cur = last.get(k) if last else None; b0 = bs.get(k.upper())
        put(wr, r, 2+len(TECHS)+j, cur/b0-1 if cur and b0 else None, PCT, bold=True, fill=SUB_FILL)
    r += 1
    wr.cell(r, 1, "지수의 누적 수익률은 기존 6개 기법 시작 시점(12/7 첫 확인) 대비입니다. 12/9에 추가된 10개 기법의 누적은 12/9부터입니다.").font = EST_FONT
    r += 3
    wr.cell(r, 1, "② 누적 수익률 추이 (그날까지의 합계)").font = Font(name=F, bold=True, size=11); r += 1
    hdr(wr, r, ["날짜"] + labels); r += 1
    for i, d in enumerate(dlist):
        put(wr, r, 1, d + ("" if dmap[d]["eod"] else " (장중)"), bold=True)
        for j, T in enumerate(TECHS):
            v = dmap[d].get(T["key"])
            put(wr, r, 2+j, v/cap-1 if v and d >= starts[T["key"]] else "시작 전", PCT)
        for j, k in enumerate(["kospi", "kosdaq"]):
            cur = dmap[d].get(k); b0 = bs.get(k.upper())
            put(wr, r, 2+len(TECHS)+j, cur/b0-1 if cur and b0 else None, PCT)
        r += 1
    if not dlist:
        wr.cell(r_first, 1, "첫 장중 실행 이후부터 기록됩니다.").font = EST_FONT
    widths(wr, [20] + [13]*(len(TECHS)+2))
    for c in range(2, len(TECHS)+4):
        wr.cell(6, c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    wr.row_dimensions[6].height = 32
    wr.freeze_panes = "B7"

    # ---------------- 일별 추적 (일자별 마지막 스냅샷)
    wd = wb.create_sheet("일별 추적")
    title(wd, "일별 평가액·수익률 추적 (하루 마지막 확인 시점 기준)")
    daily = {}
    for s in snaps: daily[s["ts"][:10]] = s
    cols = ["날짜"] + [f"{T['tab']} 평가액" for T in TECHS] + [f"{T['tab']} 수익률" for T in TECHS] + ["KOSPI", "KOSDAQ", "KOSPI 수익률", "KOSDAQ 수익률"]
    hdr(wd, 5, cols)
    for i, (d, s) in enumerate(sorted(daily.items())):
        rr = 6+i; put(wd, rr, 1, d)
        for j, T in enumerate(TECHS):
            put(wd, rr, 2+j, s.get(T["key"]), WON)
            put(wd, rr, 2+len(TECHS)+j, s.get(T["key"])/cap-1 if s.get(T["key"]) else None, PCT)
        b = 2+2*len(TECHS)
        put(wd, rr, b, s.get("kospi"), '#,##0.00'); put(wd, rr, b+1, s.get("kosdaq"), '#,##0.00')
        put(wd, rr, b+2, s["kospi"]/bs["KOSPI"]-1 if s.get("kospi") and bs.get("KOSPI") else None, PCT)
        put(wd, rr, b+3, s["kosdaq"]/bs["KOSDAQ"]-1 if s.get("kosdaq") and bs.get("KOSDAQ") else None, PCT)
    if not daily:
        wd.cell(6, 1, "첫 장중 실행 이후부터 기록됩니다.").font = EST_FONT
    widths(wd, [12] + [15]*(2*len(TECHS)) + [11, 11, 12, 12])
    wd.freeze_panes = "B6"
    if len(daily) >= 1:
        n = len(daily)
        ch = LineChart(); ch.title = "기법별 수익률 vs 지수"; ch.height = 9; ch.width = 26
        ch.y_axis.title = "수익률"; ch.y_axis.number_format = '0%'
        for j in list(range(2+len(TECHS), 2+2*len(TECHS))) + [2+2*len(TECHS)+2, 2+2*len(TECHS)+3]:
            ch.add_data(Reference(wd, min_col=j, min_row=5, max_row=5+n), titles_from_data=True)
        ch.set_categories(Reference(wd, min_col=1, min_row=6, max_row=5+n))
        ch.roundedCorners = False; ch.legend.overlay = False; ch.title.overlay = False
        ch.x_axis.delete = False; ch.y_axis.delete = False
        ws.add_chart(ch, chart_anchor)

    # ---------------- 일별 거래 횟수 (실전 적용 가능성 판단용)
    wt = wb.create_sheet("일별 거래 횟수")
    title(wt, "일자별·기법별 거래 횟수 (하루에 주문을 몇 번 냈는지)",
          "매수·매도 1건 = 주문 1번. 부분 체결의 잔량 추가 매수도 1건으로 셉니다. 매도는 사유별로 손절·익절·기타(이동평균 이탈, 관리종목 등)로 나눕니다.")
    days = sorted({x["ts"][:10] for T in TECHS for x in st["techs"][T["key"]]["trades"]})
    def cnt(tr):
        buys = sum(1 for x in tr if x["side"].startswith("매수"))
        sells = [x for x in tr if x["side"].startswith("매도")]
        stop = sum(1 for x in sells if "손절" in x["reason"])
        tgt = sum(1 for x in sells if "목표가" in x["reason"])
        return buys, len(sells), stop, tgt, len(sells) - stop - tgt, buys + len(sells)
    # 표 1: 기법별 하루 평균
    r = 5
    ws_ = wt
    ws_.cell(r, 1, "① 기법별 요약 (실험 시작부터 지금까지)").font = Font(name=F, bold=True, size=11); r += 1
    hdr(wt, r, ["기법", "거래일 수", "총 매수", "총 매도", "손절", "익절(목표가)", "기타 매도", "총 거래", "하루 평균 거래", "하루 최대 거래", "최대 거래일"]); r += 1
    n_days = max(1, len(days))
    for T in TECHS:
        tr = st["techs"][T["key"]]["trades"]
        b, s, sl, tg, ot, tot = cnt(tr)
        tdays = [d for d in days if d >= (st["techs"][T["key"]].get("start_date") or "")]
        per = {d: cnt([x for x in tr if x["ts"][:10] == d])[5] for d in tdays}
        mx_d = max(per, key=per.get) if per else None
        for j, (v, f) in enumerate(zip([T["name"], len(tdays), b, s, sl, tg, ot, tot, tot/max(1, len(tdays)), per.get(mx_d, 0) if mx_d else 0, mx_d],
                                       [None, QTY, QTY, QTY, QTY, QTY, QTY, QTY, '0.0', QTY, None])):
            put(wt, r, j+1, v, f, bold=(j == 0))
        r += 1
    wt.cell(r, 1, "참고: 첫 거래일은 10종목을 한꺼번에 사므로 매수가 10건 이상 잡힙니다. 실전 부담은 둘째 날부터의 하루 평균을 보세요. "
                  "하루 거래가 많을수록 수수료·세금과 체결 차이(슬리피지)가 커지고, 직장인이 장중에 직접 따라 하기 어렵습니다 [추정 판단 기준].").font = EST_FONT
    r += 2
    # 표 2: 일자별 상세
    wt.cell(r, 1, "② 일자별 상세 (최신순)").font = Font(name=F, bold=True, size=11); r += 1
    hdr(wt, r, ["날짜", "기법", "매수", "매도", "손절", "익절(목표가)", "기타 매도", "합계(주문 수)", "거래금액(원)", "수수료·세금(원)"]); r += 1
    if not days:
        wt.cell(r, 1, "아직 거래 없음").font = EST_FONT
    for d in reversed(days):
        day_tot = [0]*6; day_amt = day_fee = 0
        for T in TECHS:
            tr = [x for x in st["techs"][T["key"]]["trades"] if x["ts"][:10] == d]
            c = cnt(tr); amt = sum(x["amount"] for x in tr); fee = sum(x["fee"] for x in tr)
            day_tot = [a+b for a, b in zip(day_tot, c)]; day_amt += amt; day_fee += fee
            for j, (v, f) in enumerate(zip([d, T["tab"], *c, amt, fee], [None, None, QTY, QTY, QTY, QTY, QTY, QTY, WON, WON])):
                put(wt, r, j+1, v, f, fill=WARN_FILL if j == 7 and c[5] >= 10 else None)
            r += 1
        for j, (v, f) in enumerate(zip([d, f"{len(TECHS)}개 기법 합계", *day_tot, day_amt, day_fee], [None, None, QTY, QTY, QTY, QTY, QTY, QTY, WON, WON])):
            put(wt, r, j+1, v, f, bold=True, fill=SUB_FILL)
        r += 2
    wt.cell(r, 1, "노란 칸: 그 기법이 하루에 주문을 10번 이상 낸 날.").font = EST_FONT
    widths(wt, [26, 14, 9, 9, 9, 12, 10, 12, 15, 15, 12])
    wt.freeze_panes = "A5"

    # ---------------- 30분 스냅샷
    wsn = wb.create_sheet("30분 스냅샷")
    title(wsn, "30분 간격 확인 기록 (평가액 = 현금 + 보유수량×확인 시점 현재가)")
    hdr(wsn, 5, ["일시", "구분"] + [T["tab"] for T in TECHS] + ["KOSPI", "KOSDAQ"])
    for i, s in enumerate(reversed(snaps)):
        rr = 6+i; put(wsn, rr, 1, s["ts"]); put(wsn, rr, 2, "종가 정산" if s["eod"] else "장중")
        for j, T in enumerate(TECHS): put(wsn, rr, 3+j, s.get(T["key"]), WON)
        put(wsn, rr, 3+len(TECHS), s.get("kospi"), '#,##0.00'); put(wsn, rr, 4+len(TECHS), s.get("kosdaq"), '#,##0.00')
    widths(wsn, [17, 10] + [14]*len(TECHS) + [11, 11])
    wsn.freeze_panes = "C6"

    # ---------------- 미체결·예외
    we = wb.create_sheet("미체결·예외")
    title(we, "미체결·예외 기록 (최신순)", "같은 날 같은 기법·종목·유형은 한 번만 기록합니다. 처리 규칙은 '기법·규칙' 탭 아래쪽에 있습니다.")
    hdr(we, 5, ["일시", "기법", "종목명", "코드", "유형", "내용", "처리"])
    tabname = {T["key"]: T["tab"] for T in TECHS}
    exs = st.get("exceptions", [])
    if not exs:
        we.cell(6, 1, "아직 예외 없음").font = EST_FONT
    for i, x in enumerate(reversed(exs[-2000:])):
        for j, v in enumerate([x["ts"], tabname.get(x["tech"], x["tech"]), x["name"], x["code"], x["kind"], x["detail"], x["action"]]):
            put(we, 6+i, j+1, v, fill=WARN_FILL if "미체결" in x["kind"] or "대기" in x["action"] else None)
    widths(we, [17, 14, 16, 9, 26, 50, 40])
    we.freeze_panes = "A6"

    # ---------------- 스크리닝 요약
    wsc = wb.create_sheet("스크리닝 요약")
    title(wsc, "코스피·코스닥 전 종목 스크리닝 요약", f"기준일 {scr['asof'] if scr else '-'} 종가 · 일봉 수집 종목 {scr['universe'] if scr else '-'}개 · 유동성 조건 통과 {scr['liquid'] if scr else '-'}개")
    hdr(wsc, 5, ["기법", "엄격 조건 통과", "완화 조건 후보", "합계"])
    for i, T in enumerate(TECHS):
        cs = scr["cands"][T["key"]] if scr else []
        strict = sum(1 for c in cs if not c.get("relaxed"))
        for j, v in enumerate([T["name"], strict, len(cs)-strict, len(cs)]): put(wsc, 6+i, j+1, v, None if j == 0 else QTY)
    widths(wsc, [40, 15, 15, 10])

    # ---------------- 실행 로그
    wl = wb.create_sheet("실행로그")
    title(wl, "자동 실행 로그 (최근 300줄)")
    lines = open(logpath, encoding="utf-8").read().splitlines()[-300:] if os.path.exists(logpath) else []
    for i, ln in enumerate(reversed(lines)): wl.cell(5+i, 1, ln).font = Font(name=F, size=9)
    widths(wl, [140])

    wb.calculation.fullCalcOnLoad = True   # 합계 수식을 열 때 바로 계산
    tmp = path + ".tmp.xlsx"
    wb.save(tmp)
    try:
        os.replace(tmp, path); return path
    except PermissionError:
        alt = path.replace(".xlsx", "_최신(원본이 열려있음).xlsx")
        os.replace(tmp, alt); return alt
