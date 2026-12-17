"""현대케피코 2025 사업보고서(감사보고서) XBRL → 재무상태표 추출 · 자금관리 지표 계산 · 차트 생성
실행: python src/analyze.py   (필요 패키지: lxml, pandas, matplotlib)"""
import collections, pathlib
import pandas as pd
from lxml import etree
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
import logging; logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)

ROOT = pathlib.Path(__file__).resolve().parents[1]
RAW = ROOT / "data/raw"; OUT = ROOT / "data/processed"; CH = ROOT / "charts"
P = "entity00152455_2025-12-31"
NS = {"xbrli": "http://www.xbrl.org/2003/instance", "xbrldi": "http://xbrl.org/2006/xbrldi",
      "link": "http://www.xbrl.org/2003/linkbase"}
XL = "{http://www.w3.org/1999/xlink}"
AXIS = "ifrs-full:ConsolidatedAndSeparateFinancialStatementsAxis"
YEARS = ["2023-12-31", "2024-12-31", "2025-12-31"]

# 1) 인스턴스: 컨텍스트 + 팩트 -------------------------------------------------
inst = etree.parse(str(RAW / f"{P}.xbrl"))
ctx = {}
for c in inst.findall(".//xbrli:context", NS):
    mem = tuple(sorted((m.get("dimension"), m.text) for m in c.findall(".//xbrldi:explicitMember", NS)))
    i = c.find(".//xbrli:instant", NS); e = c.find(".//xbrli:endDate", NS)
    ctx[c.get("id")] = (mem, i.text if i is not None else None, e.text if e is not None else None)
rev = {v: k for k, v in inst.getroot().nsmap.items()}
facts = collections.defaultdict(dict)  # (concept, member, kind) -> {date: 억원}
for el in inst.getroot():
    cr = el.get("contextRef")
    if cr is None or not (el.text or "").lstrip("-").isdigit():
        continue
    q = etree.QName(el); mem, inst_d, end_d = ctx[cr]
    if len(mem) != 1 or mem[0][0] != AXIS:
        continue
    kind = "I" if inst_d else "D"
    facts[(f"{rev[q.namespace]}_{q.localname}", mem[0][1], kind)][inst_d or end_d] = int(el.text) / 1e8

# 2) 한글 라벨 --------------------------------------------------------------
labels = {}
for ll in etree.parse(str(RAW / f"{P}_lab-ko.xml")).iter("{%s}labelLink" % NS["link"]):
    locs = {x.get(XL+"label"): x.get(XL+"href").split("#")[1] for x in ll.findall("link:loc", NS)}
    labs = collections.defaultdict(list)
    for x in ll.findall("link:label", NS):
        labs[x.get(XL+"label")].append((x.get(XL+"role"), x.text))
    for a in ll.findall("link:labelArc", NS):
        f = locs.get(a.get(XL+"from"))
        for r, t in labs.get(a.get(XL+"to"), []):
            if r.endswith("/label"): labels.setdefault(f, t)

# 3) 표시링크 순서대로 재무상태표 구성 ------------------------------------------
pre = etree.parse(str(RAW / f"{P}_pre.xml"))
def statement(role, member):
    for pl in pre.iter("{%s}presentationLink" % NS["link"]):
        if not pl.get(XL+"role").endswith(role): continue
        locs = {x.get(XL+"label"): x.get(XL+"href").split("#")[1] for x in pl.findall("link:loc", NS)}
        ch = collections.defaultdict(list); kids = set()
        for a in pl.findall("link:presentationArc", NS):
            f, t = locs[a.get(XL+"from")], locs[a.get(XL+"to")]
            ch[f].append((float(a.get("order")), t)); kids.add(t)
        rows = []
        def walk(n, d):
            v = facts.get((n, member, "I"))
            if v: rows.append({"depth": d, "계정": labels.get(n, n).lstrip("0123456789IVX. "), "concept": n,
                               **{y[:4]: round(v.get(y, 0)) for y in YEARS}})
            for _, t in sorted(ch[n]): walk(t, d + 1)
        for r in [x for x in ch if x not in kids]: walk(r, 0)
        return pd.DataFrame(rows)

cons = statement("D210000", "ifrs-full:ConsolidatedMember")
sep = statement("D210005", "ifrs-full:SeparateMember")
cons.to_csv(OUT/"bs_consolidated_100m_krw.csv", index=False, encoding="utf-8-sig")
sep.to_csv(OUT/"bs_separate_100m_krw.csv", index=False, encoding="utf-8-sig")

# 4) 자금관리 관점 지표 (연결) -----------------------------------------------
def g(c, kind="I", m="ifrs-full:ConsolidatedMember"):
    d = facts.get((c, m, kind), {}); return pd.Series([d.get(y, 0.0) for y in YEARS], index=[y[:4] for y in YEARS])
E = "entity00152455_"
CA, CL = g("ifrs-full_CurrentAssets"), g("ifrs-full_CurrentLiabilities")
INV, AR, AP = g("ifrs-full_Inventories"), g("ifrs-full_TradeAndOtherCurrentReceivables"), g("ifrs-full_TradeAndOtherCurrentPayables")
CASH = g("ifrs-full_CashAndCashEquivalents")
LIQ = CASH + g("ifrs-full_ShorttermDepositsNotClassifiedAsCashEquivalents") + g("ifrs-full_OtherCurrentFinancialAssets")
ST_DEBT = (g(E+"ShortTermBorrowingsOfCurrentLiabilities") + g(E+"FourShortTermBorrowingsOfCurrentLiabilities")
           + g(E+"CurrentBondsOfCurrentLiabilities") + g(E+"CurrentLongTermLeaseLiabilitiesOfCurrentLiabilities"))
LT_DEBT = (g("dart_LongTermBorrowingsGross") + g(E+"LongTermCorporateBondsOfNoncurrentLiabilities")
           + g(E+"LongTermLeaseLiabilitiesOfNoncurrentLiabilities"))
DEBT = ST_DEBT + LT_DEBT
A, L, EQ = g("ifrs-full_Assets"), g("ifrs-full_Liabilities"), g("ifrs-full_Equity")
REV, COGS = g("ifrs-full_Revenue", "D"), g("ifrs-full_CostOfSales", "D")
OI = g("dart_OperatingIncomeLoss", "D"); INT = g("ifrs-full_InterestPaidClassifiedAsOperatingActivities", "D")
OCF = g("ifrs-full_CashFlowsFromUsedInOperatingActivities", "D")
CAPEX = -(g(E+"udf_CF_202431316742165OfCashFlowsFromUsedInInvestingActivities", "D")
          + g(E+"udf_CF_202431316744749OfCashFlowsFromUsedInInvestingActivities", "D"))
dso, dio, dpo = AR/REV*365, INV/COGS*365, AP/COGS*365
k = pd.DataFrame({
    "유동비율(%)": CA/CL*100, "당좌비율(%)": (CA-INV)/CL*100, "현금비율(%)": LIQ/CL*100,
    "부채비율(%)": L/EQ*100, "자기자본비율(%)": EQ/A*100, "차입금의존도(%)": DEBT/A*100,
    "총차입금(억원)": DEBT, "단기성차입금 비중(%)": ST_DEBT/DEBT*100,
    "가용유동성(억원)": LIQ, "순차입금(억원)": DEBT-LIQ, "순운전자본(억원)": CA-CL,
    "매출채권회전일수(일)": dso, "재고회전일수(일)": dio, "매입채무회전일수(일)": dpo,
    "현금전환주기(일)": dso+dio-dpo, "이자보상배율(배, 영업이익/이자지급)": OI/INT,
    "영업활동현금흐름(억원)": OCF, "설비·무형투자(억원)": CAPEX, "잉여현금흐름(억원)": OCF-CAPEX,
}).T.round(1)
k.to_csv(OUT/"treasury_kpis_consolidated.csv", encoding="utf-8-sig")
print(k.to_string())

# 5) 차트 (정적 PNG, 라이트 모드, 기본 팔레트 1~3번 슬롯) -------------------------
for f in font_manager.findSystemFonts():
    if "NotoSansCJK" in f or "NanumGothic" in f or "Malgun" in f:
        font_manager.fontManager.addfont(f)
plt.rcParams.update({"font.family": ["Noto Sans CJK KR", "NanumGothic", "Malgun Gothic", "AppleGothic"],
    "axes.unicode_minus": False, "axes.spines.top": False, "axes.spines.right": False,
    "axes.edgecolor": "#bdbdbd", "axes.labelcolor": "#666666", "xtick.color": "#666666", "ytick.color": "#666666",
    "text.color": "#191919", "axes.grid": True, "axes.axisbelow": True, "axes.grid.axis": "y", "grid.color": "#ececec", "grid.linewidth": .8})
S1, S2, S3, MUTED = "#257de0", "#f47230", "#00b894", "#bdbdbd"
yrs = list(k.columns)

def save(fig, name):
    fig.tight_layout(); fig.savefig(CH/name, dpi=160, facecolor="white"); plt.close(fig)

# (a) 유동성 비율 추이
fig, ax = plt.subplots(figsize=(7, 4))
for row, c in [("유동비율(%)", S1), ("당좌비율(%)", S2), ("현금비율(%)", S3)]:
    ax.plot(yrs, k.loc[row], color=c, lw=2, marker="o", ms=8, mec="white", mew=2)
    ax.annotate(f"{row.split('(')[0]} {k.loc[row].iloc[-1]:.0f}%", (2, k.loc[row].iloc[-1]), xytext=(8, 0),
                textcoords="offset points", va="center", fontsize=10, color="#191919")
ax.axhline(100, color=MUTED, lw=1, ls="--"); ax.text(-0.1, 103, "100%", color="#666666", fontsize=9)
ax.set_xlim(-0.2, 2.9); ax.set_ylim(0, 190); ax.set_title("연결 유동성 비율 추이", loc="left", fontsize=13, fontweight="bold")
save(fig, "01_liquidity_ratios.png")

# (b) 가용유동성 vs 단기성 차입금
fig, ax = plt.subplots(figsize=(7, 4)); w = .36; x = range(3)
b1 = ax.bar([i-w/2-.01 for i in x], k.loc["가용유동성(억원)"], w, color=S1, label="가용유동성(현금+단기예금+기타유동금융자산)")
b2 = ax.bar([i+w/2+.01 for i in x], ST_DEBT.values, w, color=S2, label="단기성 차입금(단기차입+유동성사채·장기부채)")
for bars in (b1, b2):
    for b in bars: ax.text(b.get_x()+b.get_width()/2, b.get_height()+60, f"{b.get_height():,.0f}", ha="center", fontsize=9)
ax.set_xticks(list(x), yrs); ax.set_ylabel("억원"); ax.legend(frameon=False, fontsize=9, loc="upper left")
ax.set_ylim(0, 6800); ax.set_title("가용유동성 vs 1년 내 갚아야 할 차입금", loc="left", fontsize=13, fontweight="bold")
save(fig, "02_liquidity_vs_short_debt.png")

# (c) 차입금 만기 구조
fig, ax = plt.subplots(figsize=(7, 4))
ax.bar(yrs, ST_DEBT.values, .5, color=S2, label="1년 이내(단기성)")
ax.bar(yrs, LT_DEBT.values, .5, bottom=ST_DEBT.values + 20, color=S1, label="1년 초과(장기성)")
for i, y in enumerate(yrs):
    ax.text(i, DEBT.iloc[i]+120, f"총 {DEBT.iloc[i]:,.0f}억\n단기 {k.loc['단기성차입금 비중(%)', y]:.0f}%", ha="center", fontsize=9)
ax.set_ylim(0, 8200); ax.set_ylabel("억원"); ax.legend(frameon=False, fontsize=9, loc="upper left", ncol=2)
ax.set_title("총차입금 만기 구조", loc="left", fontsize=13, fontweight="bold")
save(fig, "03_debt_maturity.png")

# (d) 현금전환주기 구성
fig, ax = plt.subplots(figsize=(7, 4))
for row, c in [("매출채권회전일수(일)", S1), ("재고회전일수(일)", S3), ("매입채무회전일수(일)", S2), ("현금전환주기(일)", "#191919")]:
    ax.plot(yrs, k.loc[row], color=c, lw=2, marker="o", ms=8, mec="white", mew=2)
    ax.annotate(f"{row.replace('(일)','')} {k.loc[row].iloc[-1]:.0f}일", (2, k.loc[row].iloc[-1]), xytext=(8, 0),
                textcoords="offset points", va="center", fontsize=10)
ax.set_xlim(-0.2, 3.1); ax.set_ylim(0, 110); ax.set_ylabel("일")
ax.set_title("운전자본 회전일수 · 현금전환주기", loc="left", fontsize=13, fontweight="bold")
save(fig, "04_cash_conversion_cycle.png")

# (e) 영업현금흐름 vs 투자
fig, ax = plt.subplots(figsize=(7, 4))
b1 = ax.bar([i-w/2-.01 for i in x], OCF.values, w, color=S1, label="영업활동현금흐름")
b2 = ax.bar([i+w/2+.01 for i in x], CAPEX.values, w, color=S2, label="유형·무형자산 취득")
for bars in (b1, b2):
    for b in bars: ax.text(b.get_x()+b.get_width()/2, b.get_height()+40, f"{b.get_height():,.0f}", ha="center", fontsize=9)
for i in x: ax.text(i, -330, f"FCF {k.loc['잉여현금흐름(억원)'].iloc[i]:+,.0f}", ha="center", fontsize=9, color="#666666")
ax.set_xticks(list(x), yrs); ax.set_ylim(-450, 2900); ax.axhline(0, color=MUTED, lw=1)
ax.set_ylabel("억원"); ax.legend(frameon=False, fontsize=9, loc="upper left")
ax.set_title("벌어들인 현금 vs 투자한 현금", loc="left", fontsize=13, fontweight="bold")
save(fig, "05_ocf_vs_capex.png")

# (f) 2025년 현금 증감 브릿지 (워터폴)
steps = [("기초현금\n(2024말)", 2587.5, "total"), ("영업활동", 218.8, "d"), ("유형자산\n취득", -1104.1, "d"),
         ("무형자산\n취득", -911.3, "d"), ("기타 투자", 309.4, "d"), ("재무활동", 53.9, "d"),
         ("환율효과", -9.6, "d"), ("기말현금\n(2025말)", 1144.6, "total")]
fig, ax = plt.subplots(figsize=(8, 4.2)); run = 0
for i, (lab, val, kind) in enumerate(steps):
    if kind == "total":
        ax.bar(i, val, .6, color=MUTED); run = val; top = val
        ax.text(i, val + 50, f"{val:,.0f}", ha="center", fontsize=9, fontweight="bold")
    else:
        bottom = run if val >= 0 else run + val
        ax.bar(i, abs(val), .6, bottom=bottom, color=S1 if val >= 0 else S2)
        ax.text(i, bottom + abs(val) + 50, f"{val:+,.0f}", ha="center", fontsize=9); run += val
ax.set_xticks(range(len(steps)), [s[0] for s in steps], fontsize=9); ax.set_ylim(0, 3200); ax.set_ylabel("억원")
ax.set_title("2025년 현금 증감: 투자가 영업현금을 크게 넘어섰다", loc="left", fontsize=13, fontweight="bold")
save(fig, "06_cash_bridge_2025.png")

# (g) 차입금 만기 사다리 (사업보고서 상환계획)
lad = pd.DataFrame({"단기차입금": [2693.0, 0, 0], "장기차입금": [0, 0, 169.7], "사채": [950, 1600, 1300]},
                   index=["2026", "2027", "2028"])
fig, ax = plt.subplots(figsize=(7, 4)); bottom = [0, 0, 0]
for col, c in [("단기차입금", S2), ("사채", S1), ("장기차입금", S3)]:
    ax.bar(lad.index, lad[col], .5, bottom=bottom, color=c, label=col)
    bottom = [b + v + (15 if v else 0) for b, v in zip(bottom, lad[col])]
for i, t in enumerate(lad.sum(axis=1)):
    ax.text(i, bottom[i] + 60, f"{t:,.0f}억", ha="center", fontsize=10, fontweight="bold")
ax.set_ylim(0, 4300); ax.set_ylabel("억원"); ax.legend(frameon=False, fontsize=9, loc="upper right")
ax.set_title("차입금 만기 사다리 (2025말 잔액 기준)", loc="left", fontsize=13, fontweight="bold")
save(fig, "07_debt_maturity_ladder.png")
