"""현대케피코 FY2025 자금현황 분석 엑셀 생성
- XBRL 본문 숫자는 xbrl_loader로 자동 입력(파란 글씨)
- 주석·원문에서 옮긴 숫자는 출처(접수번호, 주석 번호)를 옆 칸에 기록(파란 글씨)
- 지표·합계·검증은 모두 엑셀 수식(검정/초록 글씨)
실행: python src/build_workbook.py  →  reports/HyundaiKefico_Treasury_Review_FY2025.xlsx
"""
import sys, pathlib
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, LineChart, Reference

sys.path.insert(0, str(pathlib.Path(__file__).parent))
import xbrl_loader as X

ROOT = X.ROOT
OUT = ROOT / "reports" / "HyundaiKefico_Treasury_Review_FY2025.xlsx"
OUT.parent.mkdir(exist_ok=True)
facts, labels = X.load()
RPT = "DART 사업보고서(2025.12) 접수번호 20260331003855"
Q3 = "DART 분기보고서(2026.09) 접수번호 20261116001627"

# ---------- 스타일 ----------
F = "Arial"
NAVY, BLUE, LIGHT = "14284B", "234C80", "E9EFF5"
f_base = Font(name=F, size=10)
f_in = Font(name=F, size=10, color="0000FF")
f_link = Font(name=F, size=10, color="008000")
f_bold = Font(name=F, size=10, bold=True)
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
f_title = Font(name=F, size=16, bold=True, color=NAVY)
f_sub = Font(name=F, size=10, italic=True, color="666666")
f_sec = Font(name=F, size=11, bold=True, color=NAVY)
fill_hdr = PatternFill("solid", fgColor=NAVY)
fill_sec = PatternFill("solid", fgColor=LIGHT)
fill_key = PatternFill("solid", fgColor="FFFF00")
thin = Side(style="thin", color="BFBFBF")
b_bottom = Border(bottom=thin)
NUM = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'
PCT = '0.0%;(0.0%);"-"'
DAYS = '0.0"일"'
MULT = '0.0"x";(0.0"x");"-"'

wb = Workbook()
wb.remove(wb.active)

def sheet(name, title, subtitle, widths):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws["A1"] = title; ws["A1"].font = f_title
    ws["A2"] = subtitle; ws["A2"].font = f_sub
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws

def hdr(ws, row, values, col=1):
    for j, v in enumerate(values):
        c = ws.cell(row, col + j, v); c.font = f_hdr; c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30

def sec(ws, row, text, ncol):
    for j in range(1, ncol + 1):
        ws.cell(row, j).fill = fill_sec
    ws.cell(row, 1, text).font = f_sec

def put(ws, row, col, v, kind="f", fmt=NUM, bold=False):
    c = ws.cell(row, col, v)
    font = {"in": f_in, "link": f_link, "f": f_base, "txt": f_base}[kind]
    if bold: font = Font(name=F, size=10, bold=True, color=font.color)
    c.font = font
    if kind != "txt": c.number_format = fmt
    c.border = b_bottom
    return c

def note(ws, row, col, text, kind="txt"):
    c = ws.cell(row, col, text); c.font = Font(name=F, size=9, color="666666"); c.alignment = Alignment(wrap_text=False)
    return c

def v(concept, member=X.CONS, year="2025-12-31"):
    return facts.get((concept, member), {}).get(year)

REF = {}  # 키 → 셀 주소('시트'!C10) 사전, 다른 시트에서 수식으로 참조

# =====================================================================
# 0. 표지
# =====================================================================
ws = sheet("표지", "현대케피코 자금현황 분석 (FY2025)", "Treasury Position Review · 연결 기준 · 단위: 억원", [3, 22, 70])
rows = [
    ("분석 대상", "㈜현대케피코 (DART 고유번호 00152455)"),
    ("기준일", "2025-12-31 (비교: 2023·2024년 말) · 최신 업데이트: 2026-09-30 분기"),
    ("작성 목적", "개인 직무 탐구 프로젝트. 회사 내부 자료가 아닌 공시 자료 기반"),
    ("주요 출처", RPT + " / XBRL 재무제표 원본 / " + Q3),
    ("단위", "억원 (원 단위를 1억으로 나눈 값, 소수점 이하 표시 생략)"),
]
r = 4
for k, t in rows:
    ws.cell(r, 2, k).font = f_bold; ws.cell(r, 3, t).font = f_base; r += 1
r += 1; sec(ws, r, "시트 구성", 3); r += 1
toc = [("요약", "핵심 지표 대시보드와 이슈 5가지"), ("재무상태표", "연결·별도 3개년 (XBRL 원본)"),
       ("유동성", "가용유동성, 유동·당좌·현금비율, 단기 상환능력"), ("차입금현황", "차입처별 단기차입금, 회차별 사채, 만기 사다리"),
       ("운전자본", "매출채권·재고·매입채무 회전일수, 현금전환주기"), ("현금흐름", "현금 증감 브릿지, 잉여현금흐름"),
       ("조달실적", "차입·상환·사채 발행 흐름"), ("해외법인_보증", "해외 현지차입 지급보증, 연결-별도 비교"),
       ("리스크_민감도", "충당부채, 환율·금리 민감도, 시나리오 계산기"), ("2026Q3_업데이트", "최신 분기 스냅샷"),
       ("공시검증", "XBRL 계산관계 검증, DART 원문 대조"), ("출처_가정", "출처와 계산 정의")]
for k, t in toc:
    c = ws.cell(r, 2, k); c.font = Font(name=F, size=10, color=BLUE, underline="single")
    c.hyperlink = f"#'{k}'!A1"; ws.cell(r, 3, t).font = f_base; r += 1
r += 1; sec(ws, r, "범례", 3); r += 1
for txt, font in [("파란 글씨: 공시에서 옮긴 입력값 (출처를 옆 칸에 기록)", f_in), ("검정 글씨: 수식 계산값", f_base),
                  ("초록 글씨: 다른 시트를 참조하는 수식", f_link), ("노란 칸: 시나리오 가정 (바꿔서 시뮬레이션 가능)", f_base)]:
    c = ws.cell(r, 3, txt); c.font = font
    if "노란" in txt: c.fill = fill_key
    r += 1

# =====================================================================
# 2. 재무상태표 (먼저 만들어 셀 주소 확보)
# =====================================================================
ws_bs = sheet("재무상태표", "재무상태표 (연결 · 별도)", "출처: DART 제출 XBRL 원본에서 자동 추출 · 단위: 억원", [44, 12, 12, 12, 12, 10, 4, 34])
cons = X.statement("D210000", X.CONS, facts, labels)
sep = X.statement("D210005", X.SEP, facts, labels)
TOTALS = {"ifrs-full_CurrentAssets", "ifrs-full_NoncurrentAssets", "ifrs-full_Assets", "ifrs-full_CurrentLiabilities",
          "ifrs-full_NoncurrentLiabilities", "ifrs-full_Liabilities", "ifrs-full_Equity", "ifrs-full_EquityAndLiabilities",
          "ifrs-full_EquityAttributableToOwnersOfParent"}

def write_bs(ws, start, title, rows, tag):
    sec(ws, start, title, 6)
    hdr(ws, start + 1, ["계정", "2023", "2024", "2025", "증감(25-24)", "증감률"])
    r = start + 2
    for depth, lab, concept, vals in rows:
        if concept == "ifrs-full_EquityAndLiabilities": continue
        is_tot = concept in TOTALS
        c = ws.cell(r, 1, ("    " * max(depth - 2, 0)) + lab); c.font = f_bold if is_tot else f_base; c.border = b_bottom
        for j, val in enumerate(vals):
            put(ws, r, 2 + j, val if val is not None else 0, "in", NUM, bold=is_tot)
        put(ws, r, 5, f"=D{r}-C{r}", "f", NUM, bold=is_tot)
        put(ws, r, 6, f'=IF(C{r}=0,"-",E{r}/ABS(C{r}))', "f", PCT)
        REF[(tag, concept)] = r
        r += 1
    # 검증행
    a, l, e = REF[(tag, "ifrs-full_Assets")], REF[(tag, "ifrs-full_Liabilities")], REF[(tag, "ifrs-full_Equity")]
    ws.cell(r, 1, "검증: 자산 - (부채 + 자본)  → 0이면 정상").font = f_sub
    for j in range(3):
        col = get_column_letter(2 + j)
        put(ws, r, 2 + j, f"=ROUND({col}{a}-({col}{l}+{col}{e}),0)", "f", NUM)
    return r + 2

nr = write_bs(ws_bs, 4, "연결재무상태표", cons, "C")
write_bs(ws_bs, nr, "별도재무상태표 (본사)", sep, "S")
ws_bs.cell(4, 8, "XBRL concept명은 data/processed CSV 참고").font = f_sub
ws_bs.freeze_panes = "B6"

def bs(concept, year_col="D", tag="C", sheetref=True):
    """재무상태표 시트 셀 참조. year_col: B=2023, C=2024, D=2025"""
    r = REF.get((tag, concept))
    if r is None: return "0"
    return f"재무상태표!{year_col}{r}"

# =====================================================================
# 3. 유동성
# =====================================================================
ws = sheet("유동성", "유동성 분석", "연결 기준 · 단위: 억원 · 가용유동성 정의는 회사 사업보고서 'IV-4. 유동성 및 자금조달'과 동일", [46, 12, 12, 12, 12, 4, 46])
hdr(ws, 4, ["구분", "2023", "2024", "2025", "증감(25-24)", "", "설명"])
items = [
    ("현금및현금성자산", "ifrs-full_CashAndCashEquivalents"),
    ("단기금융상품(현금성 아닌 단기예금)", "ifrs-full_ShorttermDepositsNotClassifiedAsCashEquivalents"),
    ("기타유동금융자산", "ifrs-full_OtherCurrentFinancialAssets"),
]
r = 5
for lab, cpt in items:
    ws.cell(r, 1, lab).font = f_base
    for j, col in enumerate("BCD"):
        put(ws, r, 2 + j, "=" + bs(cpt, col), "link")
    put(ws, r, 5, f"=D{r}-C{r}", "f"); r += 1
ws.cell(r, 1, "가용유동성 (A)").font = f_bold
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"=SUM({col}5:{col}7)", "f", bold=True)
put(ws, r, 5, f"=D{r}-C{r}", "f", bold=True); ws.cell(r, 7, "회사 공시 2025년 말 유동성 3,349억과 일치").font = f_sub
R_LIQ = r; REF["liq"] = r; r += 2

sec(ws, r, "1년 내 상환할 차입금 (단기성 차입금)", 7); r += 1
st = [("단기차입금", "entity00152455_ShortTermBorrowingsOfCurrentLiabilities"),
      ("유동성장기부채", "entity00152455_FourShortTermBorrowingsOfCurrentLiabilities"),
      ("유동성사채", "entity00152455_CurrentBondsOfCurrentLiabilities"),
      ("유동 리스부채", "entity00152455_CurrentLongTermLeaseLiabilitiesOfCurrentLiabilities")]
s0 = r
for lab, cpt in st:
    ws.cell(r, 1, lab).font = f_base
    for j, col in enumerate("BCD"):
        put(ws, r, 2 + j, "=" + bs(cpt, col), "link")
    put(ws, r, 5, f"=D{r}-C{r}", "f"); r += 1
ws.cell(r, 1, "단기성 차입금 (B)").font = f_bold
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"=SUM({col}{s0}:{col}{r-1})", "f", bold=True)
put(ws, r, 5, f"=D{r}-C{r}", "f", bold=True)
R_STD = r; REF["std"] = r; r += 1
ws.cell(r, 1, "유동성 여유 (A - B)").font = f_bold
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"={col}{R_LIQ}-{col}{R_STD}", "f", bold=True)
put(ws, r, 5, f"=D{r}-C{r}", "f", bold=True); ws.cell(r, 7, "음수 = 보유 유동성보다 1년 내 상환액이 큼 (차환 필요)").font = f_sub
REF["gap"] = r; r += 1
ws.cell(r, 1, "단기성 차입금 커버리지 (A / B)").font = f_base
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"=IF({col}{R_STD}=0,0,{col}{R_LIQ}/{col}{R_STD})", "f", MULT)
REF["cover"] = r; r += 2

sec(ws, r, "유동성 비율", 7); r += 1
ca, cl, inv = "ifrs-full_CurrentAssets", "ifrs-full_CurrentLiabilities", "ifrs-full_Inventories"
ratios = [("유동비율 (유동자산 / 유동부채)", lambda c: f"={bs(ca,c)}/{bs(cl,c)}", "일반적 기준 100% 이상"),
          ("당좌비율 ((유동자산 - 재고) / 유동부채)", lambda c: f"=({bs(ca,c)}-{bs(inv,c)})/{bs(cl,c)}", "2025년 100% 하회"),
          ("현금비율 (가용유동성 / 유동부채)", lambda c: f"={c}{R_LIQ}/{bs(cl,c)}", "")]
for lab, fn, memo in ratios:
    ws.cell(r, 1, lab).font = f_base
    for j, col in enumerate("BCD"):
        put(ws, r, 2 + j, fn(col), "link", PCT)
    put(ws, r, 5, f"=D{r}-C{r}", "f", PCT); ws.cell(r, 7, memo).font = f_sub
    REF["ratio_" + lab[:4]] = r; r += 1
R_RATIO0 = r - 3

ch = LineChart(); ch.title = "유동성 비율 추이"; ch.height = 7; ch.width = 16
ch.add_data(Reference(ws, min_col=1, max_col=4, min_row=R_RATIO0, max_row=R_RATIO0 + 2), from_rows=True, titles_from_data=True)
ch.set_categories(Reference(ws, min_col=2, max_col=4, min_row=4))
ch.y_axis.number_format = "0%"; ch.roundedCorners = False; ch.legend.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False; ch.legend.position = "b"
ws.add_chart(ch, f"A{r+1}")

# =====================================================================
# 4. 차입금현황 (주석)
# =====================================================================
ws = sheet("차입금현황", "차입금 및 사채 현황 (2025-12-31)", "출처: " + RPT + " IV-4 '자금조달' 및 연결주석 34 · 단위: 억원", [30, 30, 10, 12, 12, 12, 12, 4, 40])
r = 4; sec(ws, r, "① 단기차입금 (차입처별)", 9); r += 1
hdr(ws, r, ["용도", "차입처", "금리(%)", "2025말", "2024말", "증감", "비고"]); r += 1
stb = [("운영자금", "Bank for Investment and Development of Vietnam", 3.10, 589.54107, 234.25994, "베트남법인 현지차입"),
       ("운영자금", "Vietcombank", 3.10, 237.98740, 1266.42247, "베트남법인 현지차입"),
       ("운영자금", "Vietnam Maritime Bank", 3.09, 554.74898, 292.34266, "베트남법인 현지차입"),
       ("운영자금", "(주)신한은행", 3.11, 129.08481, 58.39779, ""),
       ("운영자금", "(주)신한은행", None, 0, 120.76200, "2025년 상환"),
       ("운영자금", "(주)신한은행", 2.45, 30.71400, 0, ""),
       ("운영자금", "우리은행", 2.45, 30.71400, 0, ""),
       ("운영자금", "중소기업은행", 1.95, 61.42800, 0, ""),
       ("운영자금", "한국산업은행", 4.71, 215.23500, 220.50000, "USD 15,000천 추정 → 멕시코법인 보증과 동일 규모"),
       ("시설자금", "(주)하나은행", 1.51, 93.55328, 0, ""),
       ("시설자금", "한국산업은행", 3.43, 220.00000, 850.00000, ""),
       ("운영자금", "한국산업은행", 3.17, 530.00000, 0, "")]
s0 = r
for use, bank, rate, a, b, memo in stb:
    put(ws, r, 1, use, "txt"); put(ws, r, 2, bank, "txt")
    put(ws, r, 3, rate if rate is not None else 0, "in", '0.00;-0.00;"-"')
    put(ws, r, 4, a, "in"); put(ws, r, 5, b, "in"); put(ws, r, 6, f"=D{r}-E{r}", "f"); note(ws, r, 7, memo); r += 1
ws.cell(r, 1, "합계").font = f_bold
put(ws, r, 4, f"=SUM(D{s0}:D{r-1})", "f", bold=True); put(ws, r, 5, f"=SUM(E{s0}:E{r-1})", "f", bold=True); put(ws, r, 6, f"=D{r}-E{r}", "f", bold=True)
put(ws, r, 7, f'=IF(ABS(D{r}-{bs("entity00152455_ShortTermBorrowingsOfCurrentLiabilities")})<1,"재무상태표와 일치","확인 필요")', "link", "@")
R_STB = r; r += 1
ws.cell(r, 1, "가중평균 금리").font = f_base
put(ws, r, 4, f"=SUMPRODUCT(C{s0}:C{R_STB-1},D{s0}:D{R_STB-1})/D{R_STB}/100", "f", "0.00%"); r += 1
ws.cell(r, 1, "베트남 현지은행 차입 합계").font = f_base
put(ws, r, 4, f'=SUMIF(B{s0}:B{R_STB-1},"*Vietnam*",D{s0}:D{R_STB-1})+SUMIF(B{s0}:B{R_STB-1},"Vietcombank",D{s0}:D{R_STB-1})', "f")
put(ws, r, 6, f"=D{r}/D{R_STB}", "f", PCT); note(ws, r, 7, "단기차입금 중 베트남 비중"); REF["vn_share"] = (r, 6); REF["vn_amt"] = (r, 4); r += 2

sec(ws, r, "② 사채 (회차별)", 9); r += 1
hdr(ws, r, ["회차", "발행일", "금리(%)", "만기일", "2025말 잔액", "2024말 잔액", "만기연도", "", "비고"]); r += 1
bonds = [("무보증공모사채 8-2회", "2020-06-09", None, "2025-06-09", 0, 600, "2025년 상환"),
         ("무보증공모사채 10회", "2022-02-24", None, "2025-02-24", 0, 800, "2025년 상환"),
         ("무보증공모사채 11-1회", "2023-04-25", None, "2025-04-25", 0, 400, "2025년 상환"),
         ("무보증공모사채 11-2회", "2023-04-25", 4.48, "2026-04-25", 450, 450, ""),
         ("무보증공모사채 12-1회", "2024-03-22", 4.03, "2026-03-20", 500, 500, "현대차증권 100억 인수"),
         ("무보증공모사채 12-2회", "2024-03-22", 4.02, "2027-03-22", 900, 900, "현대차증권 100억 인수"),
         ("무보증공모사채 13-1회", "2025-06-09", 2.91, "2027-06-09", 700, 0, "2025년 신규 발행"),
         ("무보증공모사채 13-2회", "2025-06-09", 3.05, "2028-06-09", 1300, 0, "2025년 신규 발행 · 현대차증권 200억 인수")]
b0 = r
for name, iss, rate, mat, a, b, memo in bonds:
    put(ws, r, 1, name, "txt"); put(ws, r, 2, iss, "in", "@"); put(ws, r, 3, rate if rate else 0, "in", '0.00;-0.00;"-"')
    put(ws, r, 4, mat, "in", "@"); put(ws, r, 5, a, "in"); put(ws, r, 6, b, "in")
    put(ws, r, 7, f"=VALUE(LEFT(D{r},4))", "f", "0"); note(ws, r, 9, memo); r += 1
ws.cell(r, 1, "액면 합계").font = f_bold
put(ws, r, 5, f"=SUM(E{b0}:E{r-1})", "f", bold=True); put(ws, r, 6, f"=SUM(F{b0}:F{r-1})", "f", bold=True)
note(ws, r, 9, "장부금액은 사채할인발행차금 차감 후 (유동 949.5 + 비유동 2,893.5)"); R_BT = r; r += 1
ws.cell(r, 1, "가중평균 표면금리 (2025말 잔액 기준)").font = f_base
put(ws, r, 5, f"=SUMPRODUCT(C{b0}:C{R_BT-1},E{b0}:E{R_BT-1})/E{R_BT}/100", "f", "0.00%"); REF["bond_rate"] = r
r += 1
ws.cell(r, 1, "신규 발행(13회) 금리 vs 만기 상환분(12-1·11-2) 금리").font = f_base
put(ws, r, 5, f"=SUMPRODUCT(C{b0+6}:C{b0+7},E{b0+6}:E{b0+7})/SUM(E{b0+6}:E{b0+7})/100", "f", "0.00%")
put(ws, r, 6, f"=SUMPRODUCT(C{b0+3}:C{b0+4},E{b0+3}:E{b0+4})/SUM(E{b0+3}:E{b0+4})/100", "f", "0.00%")
note(ws, r, 9, "E: 신규 발행 금리 / F: 2026년 만기분 금리 → 2025년 신규 발행 금리가 더 낮음 (향후 효과는 시장금리에 따라 다름)"); r += 2

sec(ws, r, "③ 만기 사다리 (상환계획)", 9); r += 1
hdr(ws, r, ["구분", "2025말 잔액", "1년 이내(2026)", "2년 이내(2027)", "3년 이내(2028)", "3년 이후", "", "", "비고"]); r += 1
m0 = r
ws.cell(r, 1, "단기차입금").font = f_base
put(ws, r, 2, f"=D{R_STB}", "f"); put(ws, r, 3, f"=D{R_STB}", "f"); put(ws, r, 4, 0, "in"); put(ws, r, 5, 0, "in"); put(ws, r, 6, 0, "in")
note(ws, r, 9, "1년 내 만기 → 실무상 대부분 차환(롤오버)"); r += 1
ws.cell(r, 1, "장기차입금").font = f_base
put(ws, r, 2, 169.70894, "in"); put(ws, r, 3, 0, "in"); put(ws, r, 4, 0, "in"); put(ws, r, 5, 169.70894, "in"); put(ws, r, 6, 0, "in")
note(ws, r, 9, "(주)하나은행 시설자금 6.44%"); r += 1
ws.cell(r, 1, "사채(액면)").font = f_base
put(ws, r, 2, f"=E{R_BT}", "f")
for j, yr in enumerate([2026, 2027, 2028]):
    put(ws, r, 3 + j, f"=SUMIF($G${b0}:$G${R_BT-1},{yr},$E${b0}:$E${R_BT-1})", "f")
put(ws, r, 6, f"=B{r}-SUM(C{r}:E{r})", "f"); r += 1
ws.cell(r, 1, "합계").font = f_bold
for j in range(5):
    col = get_column_letter(2 + j); put(ws, r, 2 + j, f"=SUM({col}{m0}:{col}{r-1})", "f", bold=True)
note(ws, r, 9, "회사 공시 상환계획 합계 6,712.7억(1년 3,643 / 2년 1,600 / 3년 1,470)과 일치"); R_MT = r; REF["mat"] = r; r += 1
ws.cell(r, 1, "구간 비중").font = f_base
for j in range(4):
    col = get_column_letter(3 + j); put(ws, r, 3 + j, f"={col}{R_MT}/$B${R_MT}", "f", PCT)
r += 2
from openpyxl.chart.series import SeriesLabel
ch = BarChart(); ch.type = "col"; ch.grouping = "stacked"; ch.overlap = 100; ch.title = "만기 사다리 (억원)"; ch.height = 7; ch.width = 16
for rr, nm in zip(range(m0, m0 + 3), ["단기차입금", "장기차입금", "사채"]):
    ch.add_data(Reference(ws, min_col=3, max_col=6, min_row=rr, max_row=rr), from_rows=True, titles_from_data=False)
    ch.series[-1].tx = SeriesLabel(v=nm)
ch.set_categories(Reference(ws, min_col=3, max_col=6, min_row=m0 - 1))
ch.roundedCorners = False; ch.legend.overlay = False; ch.legend.position = "b"; ch.x_axis.delete = False; ch.y_axis.delete = False
ws.add_chart(ch, f"A{r}")
r += 16
sec(ws, r, "④ 금융기관 약정 한도 (연결주석 30)", 9); r += 1
hdr(ws, r, ["구분", "한도", "거래처", "", "", "", "", "", "비고"]); r += 1
for a, b, c in [("원화포괄한도", "460억원", "(주)하나은행 외 1"), ("매출채권담보대출", "100억원", "(주)하나은행"),
                ("무역금융", "USD 17,000천", "NH농협은행"), ("일반·시설자금대출", "USD 213,000천", "(주)신한은행 외 7"),
                ("일반·시설자금대출", "CNH 144,000천", "우리은행 외 1"), ("일반·시설자금대출", "INR 1,274,410천", "(주)하나은행"),
                ("일반·시설자금대출", "JPY 1,232,505천", "(주)하나은행"), ("수입신용장", "USD 11,000천", "국민은행 외 1")]:
    put(ws, r, 1, a, "txt"); c2 = put(ws, r, 2, b, "txt"); c2.font = f_in; put(ws, r, 3, c, "txt"); r += 1
note(ws, r, 1, "사용액(실행잔액)은 공시되지 않아 미사용 한도는 산출 불가 → 실무에서는 은행별 한도·사용액 관리표로 관리")

# =====================================================================
# 5. 운전자본
# =====================================================================
ws = sheet("운전자본", "운전자본 회전일수와 현금전환주기", "연결 기준 · 기말잔액 기준 · 단위: 억원, 일", [44, 12, 12, 12, 12, 4, 46])
hdr(ws, 4, ["구분", "2023", "2024", "2025", "증감(25-24)", "", "계산식"]); r = 5
inputs = [("매출액", "ifrs-full_Revenue", "D"), ("매출원가", "ifrs-full_CostOfSales", "D")]
for lab, cpt, _ in inputs:
    ws.cell(r, 1, lab).font = f_base
    for j, y in enumerate(X.YEARS):
        put(ws, r, 2 + j, v(cpt, year=y), "in")
    put(ws, r, 5, f"=D{r}-C{r}", "f"); note(ws, r, 7, "XBRL 포괄손익계산서"); REF["wc_" + lab] = r; r += 1
R_REV, R_COGS = 5, 6
for lab, cpt in [("매출채권 및 기타채권", "ifrs-full_TradeAndOtherCurrentReceivables"), ("재고자산", "ifrs-full_Inventories"),
                 ("매입채무 및 기타채무", "ifrs-full_TradeAndOtherCurrentPayables")]:
    ws.cell(r, 1, lab).font = f_base
    for j, col in enumerate("BCD"):
        put(ws, r, 2 + j, "=" + bs(cpt, col), "link")
    put(ws, r, 5, f"=D{r}-C{r}", "f"); r += 1
R_AR, R_INV, R_AP = 7, 8, 9
ws.cell(r, 1, "영업운전자본 (채권 + 재고 - 채무)").font = f_bold
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"={col}{R_AR}+{col}{R_INV}-{col}{R_AP}", "f", bold=True)
put(ws, r, 5, f"=D{r}-C{r}", "f", bold=True); r += 2
sec(ws, r, "회전일수", 7); r += 1
d0 = r
for lab, num, den, memo in [("매출채권 회전일수 (DSO)", R_AR, R_REV, "매출채권 / 매출액 × 365"),
                            ("재고 회전일수 (DIO)", R_INV, R_COGS, "재고자산 / 매출원가 × 365"),
                            ("매입채무 회전일수 (DPO)", R_AP, R_COGS, "매입채무 / 매출원가 × 365")]:
    ws.cell(r, 1, lab).font = f_base
    for j, col in enumerate("BCD"):
        put(ws, r, 2 + j, f"={col}{num}/{col}{den}*365", "f", DAYS)
    put(ws, r, 5, f"=D{r}-C{r}", "f", '+0.0"일";-0.0"일";"-"'); note(ws, r, 7, memo); r += 1
ws.cell(r, 1, "현금전환주기 (CCC = DSO + DIO - DPO)").font = f_bold
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"={col}{d0}+{col}{d0+1}-{col}{d0+2}", "f", DAYS, bold=True)
put(ws, r, 5, f"=D{r}-C{r}", "f", '+0.0"일";-0.0"일";"-"', bold=True); REF["ccc"] = r; R_CCC = r; r += 2
sec(ws, r, "현금 효과 (2025년 매출 기준)", 7); r += 1
ws.cell(r, 1, "일평균 매출액 (매출채권 회전일수 1일 단축 시 현금 효과)").font = f_base
put(ws, r, 4, f"=D{R_REV}/365", "f", NUM1); REF["daily_rev"] = r; r += 1
ws.cell(r, 1, "DSO를 2023년 수준으로 되돌릴 때 확보 현금").font = f_base
put(ws, r, 4, f"=(D{d0}-B{d0})*D{r-1}", "f"); note(ws, r, 7, "(2025 DSO - 2023 DSO) × 일평균 매출"); r += 1
ws.cell(r, 1, "2025년 영업활동 자산·부채 변동 (현금흐름표 주석)").font = f_base; r += 1
wc_note = [("매출채권의 증가", -761.08945), ("매입채무의 감소", -514.50105), ("충당부채의 감소(보증수리 등 사용)", -419.29105),
           ("순확정급여부채의 감소", -208.20363), ("기타 (재고·기타채권·기타채무 등)", None)]
w0 = r
for lab, val in wc_note:
    ws.cell(r, 1, "    " + lab).font = f_base
    if val is None:
        put(ws, r, 4, f"=D{r+1}-SUM(D{w0}:D{r-1})", "f")
    else:
        put(ws, r, 4, val, "in")
    r += 1
ws.cell(r, 1, "    합계").font = f_bold; put(ws, r, 4, -1626.77575, "in", bold=True); note(ws, r, 7, "연결주석 32(3) · " + RPT)

# =====================================================================
# 6. 현금흐름
# =====================================================================
ws = sheet("현금흐름", "현금 증감 브릿지와 잉여현금흐름", "연결 현금흐름표 (XBRL) · 단위: 억원", [44, 12, 12, 12, 4, 46])
hdr(ws, 4, ["구분", "2023", "2024", "2025", "", "비고"]); r = 5
cf = [("기초 현금", None, "전기말 재무상태표 현금"),
      ("영업활동현금흐름", "ifrs-full_CashFlowsFromUsedInOperatingActivities", ""),
      ("투자활동현금흐름", "ifrs-full_CashFlowsFromUsedInInvestingActivities", ""),
      ("재무활동현금흐름", "ifrs-full_CashFlowsFromUsedInFinancingActivities", ""),
      ("환율변동효과", "ifrs-full_EffectOfExchangeRateChangesOnCashAndCashEquivalents", ""),
      ("기타 (매각예정 대체 등)", "dart_ProceedsFromSalesOfNonCurrentAssetsOrDisposalGroupsClassifiedAsHeldForSaleOrAsHeldForDistributionToOwners", "")]
c0 = r
for lab, cpt, memo in cf:
    ws.cell(r, 1, lab).font = f_base
    for j, y in enumerate(X.YEARS):
        if cpt is None:
            if j == 0: put(ws, r, 2, 0, "f")  # 아래에서 역산 수식으로 대체
            else: put(ws, r, 2 + j, "=" + bs("ifrs-full_CashAndCashEquivalents", "BC"[j - 1]), "link")
        else:
            put(ws, r, 2 + j, v(cpt, year=y) or 0, "in")
    note(ws, r, 6, memo); r += 1
ws.cell(c0, 6, "2023 기초는 기말현금 - 당기증감으로 역산 (XBRL에 2022말 없음)").font = f_sub
ws.cell(r, 1, "기말 현금 (계산)").font = f_bold
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"=SUM({col}{c0}:{col}{r-1})", "f", bold=True)
R_END = r; r += 1
ws.cell(r, 1, "기말 현금 (재무상태표)").font = f_base
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, "=" + bs("ifrs-full_CashAndCashEquivalents", col), "link")
r += 1
# c0+7 must point to BS cash row for 2023 → fix reference
ws.cell(c0, 2).value = f"=B{r-1}-SUM(B{c0+1}:B{c0+5})"
ws.cell(r, 1, "검증 (계산 - 재무상태표)").font = f_sub
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"=ROUND({col}{R_END}-{col}{r-1},0)", "f")
r += 2
sec(ws, r, "잉여현금흐름 (FCF)", 6); r += 1
f0 = r
for lab, cpt in [("영업활동현금흐름", "ifrs-full_CashFlowsFromUsedInOperatingActivities"),
                 ("유형자산의 취득", "entity00152455_udf_CF_202431316742165OfCashFlowsFromUsedInInvestingActivities"),
                 ("무형자산의 취득", "entity00152455_udf_CF_202431316744749OfCashFlowsFromUsedInInvestingActivities")]:
    ws.cell(r, 1, lab).font = f_base
    for j, y in enumerate(X.YEARS):
        put(ws, r, 2 + j, v(cpt, year=y) or 0, "in")
    r += 1
ws.cell(r, 1, "잉여현금흐름 (영업CF + 설비·무형 투자)").font = f_bold
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"=SUM({col}{f0}:{col}{r-1})", "f", bold=True)
REF["fcf"] = r; r += 1
ws.cell(r, 1, "투자 / 영업CF 배수").font = f_base
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"=-({col}{f0+1}+{col}{f0+2})/{col}{f0}", "f", MULT)
note(ws, r, 6, "1x 초과 = 영업으로 번 현금보다 더 많이 투자"); r += 2
sec(ws, r, "영업활동현금흐름 구성", 6); r += 1
o0 = r
for lab, cpt, sign in [("당기순이익", "entity00152455_ProfitLossOfudf_CF_20231017173231564OfCashFlowsFromUsedInOperatingActivities", 1),
                       ("비현금 비용 가산 (감가상각·판매보증비 등)", "entity00152455_AdjustmentsToReconcileLossOfudf_CF_20231017173231564OfCashFlowsFromUsedInOperatingActivities", 1),
                       ("비현금 수익 차감", "entity00152455_AdjustmentsToReconcileProfitOfudf_CF_20231017173231564OfCashFlowsFromUsedInOperatingActivities", 1),
                       ("운전자본 변동", "entity00152455_AdjustmentsForAssetsAndLiabilitiesOfOperatingActivitiesOfudf_CF_20231017173231564OfCashFlowsFromUsedInOperatingActivities", 1),
                       ("이자 수취", "ifrs-full_InterestReceivedClassifiedAsOperatingActivities", 1),
                       ("이자 지급", "ifrs-full_InterestPaidClassifiedAsOperatingActivities", -1),
                       ("법인세 납부", "ifrs-full_IncomeTaxesPaidRefundClassifiedAsOperatingActivities", -1)]:
    ws.cell(r, 1, lab).font = f_base
    for j, y in enumerate(X.YEARS):
        put(ws, r, 2 + j, sign * (v(cpt, year=y) or 0), "in")
    r += 1
ws.cell(r, 1, "영업활동현금흐름 (구성 합계)").font = f_bold
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"=SUM({col}{o0}:{col}{r-1})", "f", bold=True)
r += 1
ws.cell(r, 1, "검증 (구성 합계 - 보고값)").font = f_sub
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"=ROUND({col}{r-1}-{col}{c0+1},0)", "f")
note(ws, r, 6, "이자·법인세는 XBRL에 양수(지급액)로 태깅 → 부호 반전해 반영")
r += 2
ch = BarChart(); ch.type = "col"; ch.title = "2025년 현금 증감 (억원)"; ch.height = 7; ch.width = 16
ch.add_data(Reference(ws, min_col=4, min_row=c0, max_row=R_END), titles_from_data=False)
ch.set_categories(Reference(ws, min_col=1, min_row=c0, max_row=R_END))
ch.legend = None; ch.roundedCorners = False; ch.x_axis.delete = False; ch.y_axis.delete = False
ws.add_chart(ch, f"A{r}")

# =====================================================================
# 7. 조달실적
# =====================================================================
ws = sheet("조달실적", "자금 조달 · 상환 실적", "연결 현금흐름표 재무활동 (XBRL) · 단위: 억원", [40, 12, 12, 12, 4, 46])
hdr(ws, 4, ["구분", "2023", "2024", "2025", "", "해석"]); r = 5
fin = [("단기차입금 차입", "entity00152455_udf_CF_2024313161315402OfCashFlowsFromUsedInFinancingActivities", ""),
       ("단기차입금 상환", "entity00152455_udf_CF_2024313161320299OfCashFlowsFromUsedInFinancingActivities", ""),
       ("사채 발행", "entity00152455_udf_CF_2024313161318522OfCashFlowsFromUsedInFinancingActivities", "2025: 13-1·13-2회 2,000억 (발행비용 차감)"),
       ("유동성사채 상환", "entity00152455_RepaymentsOfCurrentPortionOfCurrentPortionOfBondsOfCashFlowsFromUsedInFinancingActivities", ""),
       ("장기차입금 차입", "dart_ProceedsFromLongTermBorrowings", ""),
       ("유동성장기부채 상환", "entity00152455_udf_CF_2024313161321995OfCashFlowsFromUsedInFinancingActivities", ""),
       ("리스부채 상환", "entity00152455_udf_CF_2024313161327706OfCashFlowsFromUsedInFinancingActivities", ""),
       ("기타", "entity00152455_OtherOutflowsOfCashClassifiedAsFinancingActivitiesOfCashFlowsFromUsedInFinancingActivities", "")]
g0 = r
for lab, cpt, memo in fin:
    ws.cell(r, 1, lab).font = f_base
    for j, y in enumerate(X.YEARS):
        put(ws, r, 2 + j, v(cpt, year=y) or 0, "in")
    note(ws, r, 6, memo); r += 1
ws.cell(r, 1, "재무활동현금흐름 (합계)").font = f_bold
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"=SUM({col}{g0}:{col}{r-1})", "f", bold=True)
r += 1
ws.cell(r, 1, "검증 (합계 - 보고값)").font = f_sub
for j, y in enumerate(X.YEARS):
    col = "BCD"[j]; put(ws, r, 2 + j, f"=ROUND({col}{r-1}-{v('ifrs-full_CashFlowsFromUsedInFinancingActivities', year=y)},0)", "f")
r += 2
sec(ws, r, "조달 구조 지표", 6); r += 1
ws.cell(r, 1, "단기차입금 회전 배수 (차입액 / 기말잔액)").font = f_base
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"={col}{g0}/{bs('entity00152455_ShortTermBorrowingsOfCurrentLiabilities', col)}", "link", MULT)
note(ws, r, 6, "2025년 2배 이상 = 연중 만기와 재차입이 반복됨 (롤오버)"); r += 1
ws.cell(r, 1, "순차입 증감 (차입 - 상환, 리스 제외)").font = f_base
for j, col in enumerate("BCD"):
    put(ws, r, 2 + j, f"=SUM({col}{g0}:{col}{g0+5})", "f")
r += 1
ws.cell(r, 1, "이자 지급액").font = f_base
for j, y in enumerate(X.YEARS):
    put(ws, r, 2 + j, v("ifrs-full_InterestPaidClassifiedAsOperatingActivities", year=y), "in")
R_INT = r; r += 1
ws.cell(r, 1, "영업이익").font = f_base
for j, y in enumerate(X.YEARS):
    put(ws, r, 2 + j, v("dart_OperatingIncomeLoss", year=y), "in")
R_OI = r; r += 1
ws.cell(r, 1, "이자보상배율 (영업이익 / 이자 지급)").font = f_base
for j, y in enumerate(X.YEARS):
    col = "BCD"[j]; put(ws, r, 2 + j, f"={col}{R_OI}/{col}{R_INT}", "f", MULT)
note(ws, r, 6, "2025년 영업적자로 음수"); REF["icr"] = r

# =====================================================================
# 8. 해외법인_보증
# =====================================================================
ws = sheet("해외법인_보증", "해외법인 현지차입 지급보증과 연결-별도 비교", "출처: " + RPT + " 별도주석 28(5) · 단위: 원통화 천 단위 / 억원", [44, 18, 16, 16, 16, 4, 44])
r = 4; sec(ws, r, "환율 가정", 7); r += 1
ws.cell(r, 1, "USD/KRW (2025년 말)").font = f_base
c = put(ws, r, 2, 1434.9, "in", "#,##0.0"); c.fill = fill_key
note(ws, r, 7, "주석 한국산업은행 차입 215.235억 ÷ USD 15,000천으로 역산한 추정 기말환율"); R_FX = r; r += 2
sec(ws, r, "본사가 해외 종속기업에 제공한 현지차입 보증", 7); r += 1
hdr(ws, r, ["보증 대상", "담보권자", "통화", "보증금액(천)", "채권최고액(천)", "", "원화 환산 추정 (USD만, 억원)"]); r += 1
gs = [("HYUNDAI KEFICO VIETNAM", "(주)신한은행 외 7곳", "USD", 198000, 202050),
      ("KEFICO Automotive Systems (Beijing)", "(주)신한은행 외 2곳", "CNH", 120000, 144000),
      ("HYUNDAI KEFICO MEXICO", "한국산업은행", "USD", 15000, 15000),
      ("HYUNDAI KEFICO INDIA", "(주)하나은행", "INR", 1200000, 1440000),
      ("HYUNDAI KEFICO INDIA", "(주)하나은행", "JPY", 1700000, 2040000)]
g0 = r
for a, b, cur, amt, mx in gs:
    put(ws, r, 1, a, "txt"); put(ws, r, 2, b, "txt"); put(ws, r, 3, cur, "txt")
    put(ws, r, 4, amt, "in"); put(ws, r, 5, mx, "in")
    put(ws, r, 7, f'=IF(C{r}="USD",D{r}*1000*$B${R_FX}/100000000,0)', "f", NUM1); r += 1
ws.cell(r, 1, "USD 보증 합계 (원화 환산 추정)").font = f_bold; put(ws, r, 7, f"=SUM(G{g0}:G{r-1})", "f", NUM1, bold=True)
REF["guar_usd"] = r; r += 1
ws.cell(r, 1, "별도 자본 대비 USD 보증 비율").font = f_base
put(ws, r, 7, f"=G{r-1}/{bs('ifrs-full_Equity','D','S')}", "link", PCT)
r += 1; note(ws, r, 1, "CNH·INR·JPY 보증은 해당 통화 기말환율 미확보로 환산 생략 → 실무에서는 서울외국환중개 매매기준율 적용")
r += 1; note(ws, r, 1, "관련 공시: 타인을위한채무보증결정 (2025.07.21, 2026.02.26, 2026.06.19)")
r += 2
sec(ws, r, "연결 - 별도 차이로 본 종속기업 규모 (2025-12-31)", 7); r += 1
hdr(ws, r, ["항목", "연결", "별도(본사)", "차이(≈종속기업)", "차이 비중", "", "비고"]); r += 1
for lab, cc, ss in [("현금및현금성자산", "ifrs-full_CashAndCashEquivalents", "ifrs-full_CashAndCashEquivalents"),
                    ("재고자산", "ifrs-full_Inventories", "ifrs-full_Inventories"),
                    ("유형자산", "ifrs-full_PropertyPlantAndEquipment", "ifrs-full_PropertyPlantAndEquipment"),
                    ("단기차입금", "entity00152455_ShortTermBorrowingsOfCurrentLiabilities", "entity00152455_ThreeOfCurrentLiabilities")]:
    ws.cell(r, 1, lab).font = f_base
    put(ws, r, 2, "=" + bs(cc), "link"); put(ws, r, 3, "=" + bs(ss, "D", "S"), "link")
    put(ws, r, 4, f"=B{r}-C{r}", "f"); put(ws, r, 5, f"=IF(B{r}=0,0,D{r}/B{r})", "f", PCT)
    if lab == "단기차입금": REF["sub_std"] = r; note(ws, r, 7, "베트남 현지은행 차입(차입금현황 시트)과 연결됨")
    r += 1
note(ws, r, 1, "내부거래 제거 영향이 섞여 있어 정확한 종속기업 수치는 아님 (규모 파악용)"); r += 1
ws.cell(r, 1, "종속·관계기업 투자 (별도)").font = f_base
put(ws, r, 2, "=" + bs("ifrs-full_InvestmentsInSubsidiariesJointVenturesAndAssociates", "B", "S"), "link")
put(ws, r, 3, "=" + bs("ifrs-full_InvestmentsInSubsidiariesJointVenturesAndAssociates", "D", "S"), "link")
put(ws, r, 4, f"=C{r}-B{r}", "f"); note(ws, r, 7, "B: 2023 / C: 2025 / D: 2년간 증가")
r += 2
sec(ws, r, "해외사업환산손익 (기타포괄손익)", 7); r += 1
hdr(ws, r, ["구분", "2023", "2024", "2025", "", "", ""]); r += 1
ws.cell(r, 1, "해외사업환산손익").font = f_base
for j, y in enumerate(X.YEARS):
    put(ws, r, 2 + j, v("entity00152455_GainLossOnOverseasBusinessTranslationOfOtherComprehensiveIncomeThatWillBeReclassifiedToProfitOrLossNetOfTax", year=y), "in")

# =====================================================================
# 9. 리스크_민감도
# =====================================================================
ws = sheet("리스크_민감도", "리스크 요인과 민감도", "출처: 연결주석 16(충당부채), 34(재무위험관리) · 단위: 억원 · 노란 칸을 바꿔 시뮬레이션", [46, 14, 14, 14, 14, 14, 4, 40])
r = 4; sec(ws, r, "① 제품보증충당부채 변동 (2025)", 8); r += 1
hdr(ws, r, ["구분", "기초", "전입", "사용", "기타", "기말", "", "비고"]); r += 1
p0 = r
for lab, a, b, c_, d in [("제품보증충당부채", 542.67108, 1255.05567, -281.36829, 11.19954),
                         ("기타충당부채(협력사 보상 등)", 207.67648, -8.23679, -108.62436, 0)]:
    ws.cell(r, 1, lab).font = f_base
    for j, val in enumerate([a, b, c_, d]):
        put(ws, r, 2 + j, val, "in")
    put(ws, r, 6, f"=SUM(B{r}:E{r})", "f"); r += 1
ws.cell(r, 1, "합계").font = f_bold
for j in range(5):
    col = get_column_letter(2 + j); put(ws, r, 2 + j, f"=SUM({col}{p0}:{col}{r-1})", "f", bold=True)
put(ws, r, 8, f'=IF(ABS(F{r}-({bs("ifrs-full_CurrentProvisions")}+{bs("ifrs-full_NoncurrentProvisions")}))<1,"재무상태표 충당부채와 일치","확인 필요")', "link", "@")
R_PROV = r; r += 1
ws.cell(r, 1, "판매보증비 (판관비 내)  2024 → 2025").font = f_base
put(ws, r, 2, 437.60848, "in"); put(ws, r, 3, 1284.35407, "in"); put(ws, r, 4, f"=C{r}-B{r}", "f")
note(ws, r, 8, "판관비 증가(928억)의 대부분을 설명 · 연결주석 23"); REF["warranty"] = r; r += 1
ws.cell(r, 1, "2026년 9월 말 충당부채 (유동+비유동)").font = f_base
put(ws, r, 2, 1237.39891, "in"); put(ws, r, 4, f"=B{r}-F{R_PROV}", "f"); note(ws, r, 8, "9개월간 약 380억 감소 (사용액과 환입액은 구분 공시되지 않음) · " + "분기보고서")
r += 2
sec(ws, r, "② 회사 공시 민감도 (세전이익 영향)", 8); r += 1
hdr(ws, r, ["요인", "상승 시", "하락 시", "", "", "", "", "비고"]); r += 1
for lab, up in [("USD 환율 5%", -63.60395), ("EUR 환율 5%", -23.93011), ("JPY 환율 5%", -8.23457), ("CHF 환율 5%", -0.19900), ("CNH 환율 5%", 0.05382)]:
    ws.cell(r, 1, lab).font = f_base; put(ws, r, 2, up, "in", NUM1); put(ws, r, 3, f"=-B{r}", "f", NUM1)
    if lab.startswith("USD"): R_USD = r
    r += 1
note(ws, r - 5, 8, "원화 약세 시 손실 → 외화 순부채(매입 등) 포지션")
ws.cell(r, 1, "금리 1%p (장단기차입금)").font = f_base; put(ws, r, 2, -7.30438, "in", NUM1); put(ws, r, 3, f"=-B{r}", "f", NUM1); R_RATE = r
note(ws, r, 8, "변동금리 차입 약 730억 수준으로 추정 (나머지는 고정금리)"); r += 2

sec(ws, r, "③ 시나리오 계산기 (가정 변경 가능)", 8); r += 1
hdr(ws, r, ["가정", "값", "", "현금 영향(억원)", "", "", "", "계산 근거"]); r += 1
s_start = r
ws.cell(r, 1, "매출채권 회수 지연 (일)").font = f_base; c = put(ws, r, 2, 10, "in", "0"); c.fill = fill_key
put(ws, r, 4, f"=-B{r}*운전자본!D{REF['daily_rev']}", "link"); note(ws, r, 8, "지연일수 × 2025 일평균 매출"); r += 1
ws.cell(r, 1, "변동금리 상승 (%p)").font = f_base; c = put(ws, r, 2, 1.0, "in", "0.0"); c.fill = fill_key
put(ws, r, 4, f"=B{r}*B{R_RATE}", "f"); note(ws, r, 8, "회사 공시 1%p 민감도 × 상승폭 (연간)"); r += 1
ws.cell(r, 1, "원/달러 환율 변동 (%)").font = f_base; c = put(ws, r, 2, 0.10, "in", PCT); c.fill = fill_key
put(ws, r, 4, f"=B{r}/0.05*B{R_USD}", "f"); note(ws, r, 8, "회사 공시 USD 5% 민감도 비례 확대 (화폐성 항목 기준)"); r += 1
ws.cell(r, 1, "추가 품질비용 현금 유출").font = f_base; c = put(ws, r, 2, 300, "in"); c.fill = fill_key
put(ws, r, 4, f"=-B{r}", "f"); note(ws, r, 8, "가정치 (예: 잔여 보증충당부채의 일부)"); r += 1
ws.cell(r, 1, "단기차입금 차환 실패 비율").font = f_base; c = put(ws, r, 2, 0.2, "in", PCT); c.fill = fill_key
put(ws, r, 4, f"=-B{r}*차입금현황!D{R_STB}", "link"); note(ws, r, 8, "만기 단기차입금 중 재차입 못하는 비율"); r += 1
ws.cell(r, 1, "시나리오 현금 영향 합계").font = f_bold; put(ws, r, 4, f"=SUM(D{s_start}:D{r-1})", "f", bold=True); r += 1
ws.cell(r, 1, "2025말 가용유동성").font = f_base; put(ws, r, 4, f"=유동성!D{REF['liq']}", "link"); r += 1
ws.cell(r, 1, "2026년 사채 만기 상환").font = f_base; put(ws, r, 4, f"=-SUMIF(차입금현황!G:G,2026,차입금현황!E:E)", "link"); r += 1
ws.cell(r, 1, "스트레스 후 잔여 유동성").font = f_bold; put(ws, r, 4, f"=D{r-3}+D{r-2}+D{r-1}", "f", bold=True)
put(ws, r, 5, f'=IF(D{r}<0,"부족: 추가 조달 필요","유지 가능")', "f", "@"); note(ws, r, 8, "영업현금 유입과 설비·개발 투자 지출을 모두 제외한 단순 점검"); REF["stress"] = r

# =====================================================================
# 10. 2026Q3_업데이트
# =====================================================================
q3 = X.load_period()
E26, E25 = (None, "2026-09-30"), (None, "2025-12-31")
YTD26, YTD25 = ("2026-01-01", "2026-09-30"), ("2025-01-01", "2025-09-30")
QTR26, QTR25 = ("2026-07-01", "2026-09-30"), ("2025-07-01", "2025-09-30")
def q3v(concept, per=E26): return q3[(concept, per)]
ws = sheet("2026Q3_업데이트", "최신 분기 업데이트 (2026-09-30)", "출처: " + Q3 + " · XBRL 원본(data/raw/entity00152455_2026-09-30.*) 자동 입력 · 연결 · 단위: 억원", [40, 14, 14, 14, 4, 50])
hdr(ws, 4, ["구분", "2025-12-31", "2026-09-30", "증감", "", "비고"]); r = 5
q = [("자산총계", "ifrs-full_Assets"), ("부채총계", "ifrs-full_Liabilities"), ("자본총계", "ifrs-full_Equity"),
     ("현금및현금성자산", "ifrs-full_CashAndCashEquivalents"), ("단기금융상품", "ifrs-full_ShorttermDepositsNotClassifiedAsCashEquivalents"),
     ("기타유동금융자산", "ifrs-full_OtherCurrentFinancialAssets"),
     ("매출채권", "ifrs-full_TradeAndOtherCurrentReceivables"),
     ("단기차입금", "entity00152455_ShortTermBorrowingsOfCurrentLiabilities"), ("유동성사채", "entity00152455_CurrentBondsOfCurrentLiabilities"),
     ("유동 리스부채", "entity00152455_CurrentLongTermLeaseLiabilitiesOfCurrentLiabilities"),
     ("장기차입금", "dart_LongTermBorrowingsGross"), ("사채(비유동)", "entity00152455_LongTermCorporateBondsOfNoncurrentLiabilities"),
     ("충당부채(유동)", "ifrs-full_CurrentProvisions"), ("충당부채(비유동)", "ifrs-full_NoncurrentProvisions")]
q0 = r; QR = {}
for lab, cpt in q:
    ws.cell(r, 1, lab).font = f_base; put(ws, r, 2, "=" + bs(cpt), "link"); put(ws, r, 3, q3v(cpt), "in"); put(ws, r, 4, f"=C{r}-B{r}", "f")
    if abs(q3v(cpt, E25) - (facts[(cpt, X.CONS)].get("2025-12-31") or 0)) > 0.01:
        note(ws, r, 6, "분기보고서의 2025말 비교값과 사업보고서 값이 다름 → 확인 필요")
    QR[lab] = r; r += 1
note(ws, QR["기타유동금융자산"], 6, "2026년 중 약 1,408억 증가 → 현금·단기예금 감소분의 상당 부분이 운용 형태 변경으로 추정")
r += 1; sec(ws, r, "지표", 6); r += 1
L = lambda *ks: "+".join("{c}%d" % QR[k] for k in ks)
metrics = [("부채비율", "={c}%d/{c}%d" % (QR["부채총계"], QR["자본총계"]), PCT, ""),
           ("가용유동성 (현금+단기금융상품+기타유동금융자산)", "=" + L("현금및현금성자산", "단기금융상품", "기타유동금융자산"), NUM, "회사 사업보고서 유동성 정의와 동일"),
           ("1년 내 상환 차입금 (단기차입+유동성사채+유동리스)", "=" + L("단기차입금", "유동성사채", "유동 리스부채"), NUM, "유동성 시트 '단기성 차입금'과 같은 정의"),
           ("총차입금 (리스 제외)", "=" + L("단기차입금", "유동성사채", "장기차입금", "사채(비유동)"), NUM, ""),
           ("사채 합계 (유동+비유동)", "=" + L("유동성사채", "사채(비유동)"), NUM, "")]
m0 = r
for lab, fml, fmt, memo in metrics:
    ws.cell(r, 1, lab).font = f_base
    put(ws, r, 2, fml.format(c="B"), "f", fmt); put(ws, r, 3, fml.format(c="C"), "f", fmt)
    put(ws, r, 4, f"=C{r}-B{r}", "f", fmt); note(ws, r, 6, memo); r += 1
ws.cell(r, 1, "순차입금 (총차입금 - 가용유동성)").font = f_bold
put(ws, r, 2, f"=B{m0+3}-B{m0+1}", "f", bold=True); put(ws, r, 3, f"=C{m0+3}-C{m0+1}", "f", bold=True); put(ws, r, 4, f"=C{r}-B{r}", "f"); r += 1
ws.cell(r, 1, "유동성 여유 (가용유동성 - 1년 내 상환)").font = f_bold
put(ws, r, 2, f"=B{m0+1}-B{m0+2}", "f", bold=True); put(ws, r, 3, f"=C{m0+1}-C{m0+2}", "f", bold=True); put(ws, r, 4, f"=C{r}-B{r}", "f")
note(ws, r, 6, "유동성사채 1,598억은 2027년 3·6월 만기(12-2·13-1회)"); REF["q3gap"] = r; r += 2
sec(ws, r, "손익·현금흐름", 6); r += 1
hdr(ws, r, ["구분", "2025", "2026", "증감률", "", "비고"]); r += 1
for lab, cpt, a, b in [("매출액 (1~9월 누적)", "ifrs-full_Revenue", YTD25, YTD26), ("영업이익 (1~9월 누적)", "dart_OperatingIncomeLoss", YTD25, YTD26),
                       ("당기순이익 (1~9월 누적)", "ifrs-full_ProfitLoss", YTD25, YTD26),
                       ("영업활동현금흐름 (1~9월 누적)", "ifrs-full_CashFlowsFromUsedInOperatingActivities", YTD25, YTD26),
                       ("3분기(7~9월) 매출액", "ifrs-full_Revenue", QTR25, QTR26), ("3분기(7~9월) 영업이익", "dart_OperatingIncomeLoss", QTR25, QTR26)]:
    ws.cell(r, 1, lab).font = f_base; put(ws, r, 2, q3v(cpt, a), "in"); put(ws, r, 3, q3v(cpt, b), "in"); put(ws, r, 4, f"=C{r}/B{r}-1", "f", PCT); r += 1

# =====================================================================
# 11. 공시검증
# =====================================================================
ws = sheet("공시검증", "공시 데이터 검증", "① XBRL 계산관계 자동 검증  ② DART 원문 대조 · 단위: 억원", [40, 14, 14, 14, 12, 4, 60])
r = 4; sec(ws, r, "① XBRL 계산관계(_cal.xml) 검증 결과", 7); r += 1
cv = pd.read_csv(ROOT / "data/processed/calc_validation.csv")
summ = cv.groupby(["재무제표", "구분"])["판정"].agg(검사수="count", 불일치=lambda s: (s == "불일치").sum()).reset_index()
hdr(ws, r, ["재무제표", "구분", "검사 수", "불일치", "일치율"]); r += 1
v0 = r
for _, row in summ.iterrows():
    put(ws, r, 1, row["재무제표"], "txt"); put(ws, r, 2, row["구분"], "txt")
    put(ws, r, 3, int(row["검사수"]), "in", "0"); put(ws, r, 4, int(row["불일치"]), "in", "0"); put(ws, r, 5, f"=1-D{r}/C{r}", "f", PCT); r += 1
ws.cell(r, 1, "합계").font = f_bold; put(ws, r, 3, f"=SUM(C{v0}:C{r-1})", "f", "0", True); put(ws, r, 4, f"=SUM(D{v0}:D{r-1})", "f", "0", True)
put(ws, r, 5, f"=1-D{r}/C{r}", "f", PCT, True); r += 2
sec(ws, r, "차이가 있는 항목", 7); r += 1
hdr(ws, r, ["항목", "보고값", "계산값", "차이", "판정", "", "원인 분석"]); r += 1
issues = [("별도 당기순이익 (2025)", -755.27708, -1309.73, "법인세 부호 표기 차이", "원문 표기 '법인세수익(비용) 277억'(수익)인데 XBRL은 법인세비용 계정에 +277억으로 태깅 → 비용으로 읽힘. 2023·2024년도 동일 패턴"),
          ("별도 당기순이익 (2024)", -96.16992, -311.8, "법인세 부호 표기 차이", "원문 법인세수익 107.8억 → XBRL 비용 +107.8억"),
          ("별도 당기순이익 (2023)", 750.18307, 878.8, "법인세 부호 표기 차이", "원문 법인세비용 64.3억 → XBRL 비용 -64.3억"),
          ("연결 투자활동현금흐름 (2023)", -730.67, -772.83, "계산 가중치 표기 차이 추정", "'종속기업의 처분으로 인한 증가'(21.1억)에 가중치 -1 지정 → +1이어야 합계 일치 (차이 = 21.1 × 2)")]
for a, b, c_, d, e in issues:
    put(ws, r, 1, a, "txt"); put(ws, r, 2, b, "in", NUM1); put(ws, r, 3, c_, "in", NUM1); put(ws, r, 4, f"=B{r}-C{r}", "f", NUM1)
    put(ws, r, 5, d, "txt"); note(ws, r, 7, e); r += 1
note(ws, r, 1, "대조한 재무제표 본문 숫자는 모두 일치. 4건은 XBRL의 부호·가중치 표기 차이로 추정하며, 분석에는 DART 원문 기준의 값을 사용")
r += 2
sec(ws, r, "② XBRL 추출값 vs DART 사업보고서 원문 대조 (2025-12-31, 연결)", 7); r += 1
hdr(ws, r, ["계정", "XBRL", "DART 원문", "차이", "판정", "", "원문 위치"]); r += 1
chk = [("자산총계", "ifrs-full_Assets", 23179.52684), ("부채총계", "ifrs-full_Liabilities", 13227.55824),
       ("자본총계", "ifrs-full_Equity", 9951.96859), ("현금및현금성자산", "ifrs-full_CashAndCashEquivalents", 1144.59412),
       ("매출채권", "ifrs-full_TradeAndOtherCurrentReceivables", 5496.42592), ("단기차입금", "entity00152455_ShortTermBorrowingsOfCurrentLiabilities", 2693.00654),
       ("유동성사채", "entity00152455_CurrentBondsOfCurrentLiabilities", 949.53268), ("사채(비유동)", "entity00152455_LongTermCorporateBondsOfNoncurrentLiabilities", 2893.48312),
       ("충당부채(유동)", "ifrs-full_CurrentProvisions", 1456.73974)]
for lab, cpt, dart in chk:
    put(ws, r, 1, lab, "txt"); put(ws, r, 2, "=" + bs(cpt), "link", NUM1); put(ws, r, 3, dart, "in", NUM1)
    put(ws, r, 4, f"=B{r}-C{r}", "f", NUM1); put(ws, r, 5, f'=IF(ABS(D{r})<0.5,"일치","불일치")', "f", "@"); note(ws, r, 7, "III-2-1 연결 재무상태표"); r += 1
put(ws, r, 1, "가용유동성 (회사 정의)", "txt"); put(ws, r, 2, f"=유동성!D{REF['liq']}", "link", NUM1); put(ws, r, 3, 3349.23, "in", NUM1)
put(ws, r, 4, f"=B{r}-C{r}", "f", NUM1); put(ws, r, 5, f'=IF(ABS(D{r})<0.5,"일치","불일치")', "f", "@"); note(ws, r, 7, "IV-4 유동성 및 자금조달과 지출")


# =====================================================================
# 12. 출처_가정
# =====================================================================
ws = sheet("출처_가정", "출처와 계산 정의", "", [30, 100])
r = 4; sec(ws, r, "출처", 2); r += 1
for a, b in [("XBRL 원본", "DART 제출 현대케피코 2025 사업연도 XBRL 패키지 (entity00152455_2025-12-31.*) → 재무상태표·손익·현금흐름 본문 숫자"),
             ("사업보고서", RPT + " · III-2 연결재무제표, III-3 연결주석(16 충당부채, 23 판관비, 30 약정, 32 현금흐름, 34 재무위험관리), III-5 별도주석 28(지급보증), IV-4 유동성 및 자금조달"),
             ("분기보고서", Q3 + " · XBRL 원본(연결 재무상태표·포괄손익계산서·현금흐름표) 자동 입력"),
             ("기타 공시", "타인을위한채무보증결정 (2025.07.21, 2026.02.26, 2026.06.19)")]:
    ws.cell(r, 1, a).font = f_bold; ws.cell(r, 2, b).font = f_base; r += 1
r += 1; sec(ws, r, "계산 정의", 2); r += 1
for a, b in [("가용유동성", "현금및현금성자산 + 단기금융상품 + 기타유동금융자산 (회사 사업보고서 '유동성' 정의와 동일)"),
             ("단기성 차입금", "단기차입금 + 유동성장기부채 + 유동성사채 + 유동 리스부채"),
             ("총차입금", "단기성 차입금 + 장기차입금 + 사채 + 비유동 리스부채 (요약 시트 비중은 주석 상환계획 기준, 리스 제외)"),
             ("순차입금", "총차입금(리스 제외) - 가용유동성"),
             ("회전일수", "기말잔액 기준. DSO = 매출채권/매출×365, DIO = 재고/매출원가×365, DPO = 매입채무/매출원가×365"),
             ("잉여현금흐름", "영업활동현금흐름 + 유형자산 취득 + 무형자산 취득 (취득은 음수)"),
             ("이자보상배율", "영업이익 / 현금흐름표상 이자 지급액"),
             ("USD/KRW 1,434.9", "주석의 한국산업은행 USD 차입(215.235억 / USD 15,000천)에서 역산한 추정치"),
             ("한계", "공시 자료 기반 외부 분석이며 회사 내부 자금계획·한도 사용액·월중 잔액은 반영되지 않음. 시나리오 값은 가정치")]:
    ws.cell(r, 1, a).font = f_bold; c = ws.cell(r, 2, b); c.font = f_base; c.alignment = Alignment(wrap_text=True); r += 1

# =====================================================================
# 1. 요약 (마지막에 작성해 모든 참조 확보)
# =====================================================================
ws = sheet("요약", "자금현황 요약 (FY2025)", "연결 기준 · 단위: 억원 · 모든 수치는 각 시트 수식과 연결", [40, 13, 13, 13, 13, 4, 56])
wb.move_sheet("요약", offset=1 - wb.sheetnames.index("요약"))
hdr(ws, 4, ["핵심 지표", "2023", "2024", "2025", "판단", "", "한 줄 해석"]); r = 5
kp = [("가용유동성", "유동성!{c}%d" % REF["liq"], NUM, "", "현금+단기금융상품+기타금융자산, 1년 새 1,686억 감소"),
      ("단기성 차입금", "유동성!{c}%d" % REF["std"], NUM, "", "1년 내 갚아야 할 차입금"),
      ("유동성 여유 (가용 - 단기성)", "유동성!{c}%d" % REF["gap"], NUM, "neg", "최근 3개년 중 2025년에 처음 음수 → 만기 관리 필요"),
      ("유동비율", "유동성!{c}%d" % REF["ratio_유동비율"], PCT, "", ""),
      ("당좌비율", "유동성!{c}%d" % REF["ratio_당좌비율"], PCT, "lt1", "100% 하회"),
      ("총차입금 만기 1년 이내 비중", "차입금현황!C%d/차입금현황!B%d" % (REF["mat"], REF["mat"]), PCT, "", "2025말 기준 (사채 차환으로 2024년 72%에서 하락)"),
      ("현금전환주기", "운전자본!{c}%d" % REF["ccc"], DAYS, "", "매출채권 회수 지연이 주 원인"),
      ("잉여현금흐름", "현금흐름!{c}%d" % REF["fcf"], NUM, "neg", "영업CF 219억 vs 투자 2,015억"),
      ("이자보상배율", "조달실적!{c}%d" % REF["icr"], MULT, "lt1", "영업적자로 음수 전환")]
for lab, ref, fmt, rule, memo in kp:
    ws.cell(r, 1, lab).font = f_base
    for j, col in enumerate("BCD"):
        f_ = ref.format(c=col) if "{c}" in ref else (ref if col == "D" else None)
        if f_: put(ws, r, 2 + j, "=" + f_, "link", fmt)
    if rule == "neg": put(ws, r, 5, f'=IF(D{r}<0,"주의","양호")', "f", "@")
    elif rule == "lt1": put(ws, r, 5, f'=IF(D{r}<1,"주의","양호")', "f", "@")
    note(ws, r, 7, memo); r += 1
r += 1; sec(ws, r, "핵심 이슈와 자금관리 시사점", 7); r += 1
issues = [("1. 유동성과 만기 관리", "가용유동성 3,349억 < 1년 내 상환 차입금 3,653억. 2026년 9월 말에는 가용유동성 3,488억 vs 1년 내 상환 4,539억 (차이 1,052억)"),
          ("2. 품질비용과 충당부채", "판매보증비 438억 → 1,284억. 제품보증충당부채 1,528억은 향후 현금 지출로 이어질 수 있음 (2026년 9개월간 약 380억 감소)"),
          ("3. 만기 장기화 조달", "2025년 6월 사채 2,000억(2.91~3.05%) 발행으로 만기 사채 1,800억 차환·만기 연장. 다만 2026~2027년 사채 만기 2,550억 대기"),
          ("4. 해외법인 차입과 보증", "단기차입금의 약 51%가 베트남 현지은행 차입. 본사 보증 USD 213,000천(베트남·멕시코) + CNH·INR·JPY 보증"),
          ("5. 운전자본 관리", "매출채권 회수 62일 → 74일. 1일 단축 시 약 74억 현금 확보 → 회수 관리가 유동성 개선에 도움")]
for a, b in issues:
    ca_ = ws.cell(r, 1, a); ca_.font = f_bold; ca_.alignment = Alignment(vertical="top")
    c = ws.cell(r, 2, b); c.font = f_base; ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
    c.alignment = Alignment(wrap_text=True, vertical="top"); ws.row_dimensions[r].height = 30; r += 1
r += 1; sec(ws, r, "스트레스 점검 (리스크_민감도 시트 시나리오)", 7); r += 1
ws.cell(r, 1, "스트레스 후 잔여 유동성").font = f_bold
put(ws, r, 4, f"=리스크_민감도!D{REF['stress']}", "link", NUM, True); put(ws, r, 5, f'=IF(D{r}<0,"주의","양호")', "f", "@")
note(ws, r, 7, "회수 10일 지연·금리 1%p·환율 10%·품질비용 300억·차환 실패 20% 가정")

# 공통: 인쇄 설정
for w in wb.worksheets:
    w.page_setup.orientation = "landscape"; w.page_setup.fitToWidth = 1; w.sheet_properties.pageSetUpPr.fitToPage = True
    w.page_setup.fitToHeight = 0
wb.active = 1
wb.save(OUT)
print("saved", OUT)
