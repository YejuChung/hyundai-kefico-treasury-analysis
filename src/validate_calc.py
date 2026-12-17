"""XBRL 계산관계(_cal.xml) 검증: 부모 합계 = Σ(자식 × 가중치) 인지 연도별로 확인
실행: python src/validate_calc.py  →  data/processed/calc_validation.csv"""
import collections, pathlib
import pandas as pd
from lxml import etree

ROOT = pathlib.Path(__file__).resolve().parents[1]
RAW = ROOT / "data/raw"; P = "entity00152455_2025-12-31"
NS = {"xbrli": "http://www.xbrl.org/2003/instance", "xbrldi": "http://xbrl.org/2006/xbrldi",
      "link": "http://www.xbrl.org/2003/linkbase"}
XL = "{http://www.w3.org/1999/xlink}"
AXIS = "ifrs-full:ConsolidatedAndSeparateFinancialStatementsAxis"
ROLES = {"D210000": ("재무상태표", "연결", "ifrs-full:ConsolidatedMember"),
         "D210005": ("재무상태표", "별도", "ifrs-full:SeparateMember"),
         "D431410": ("포괄손익계산서", "연결", "ifrs-full:ConsolidatedMember"),
         "D431415": ("포괄손익계산서", "별도", "ifrs-full:SeparateMember"),
         "D520000": ("현금흐름표", "연결", "ifrs-full:ConsolidatedMember"),
         "D520005": ("현금흐름표", "별도", "ifrs-full:SeparateMember")}

inst = etree.parse(str(RAW / f"{P}.xbrl"))
ctx = {}
for c in inst.findall(".//xbrli:context", NS):
    mem = tuple(sorted((m.get("dimension"), m.text) for m in c.findall(".//xbrldi:explicitMember", NS)))
    i = c.find(".//xbrli:instant", NS); e = c.find(".//xbrli:endDate", NS)
    ctx[c.get("id")] = (mem, (i if i is not None else e).text)
rev = {v: k for k, v in inst.getroot().nsmap.items()}
facts = collections.defaultdict(dict)
for el in inst.getroot():
    cr = el.get("contextRef")
    if cr is None or not (el.text or "").lstrip("-").isdigit(): continue
    mem, d = ctx[cr]
    if len(mem) == 1 and mem[0][0] == AXIS:
        q = etree.QName(el)
        facts[(f"{rev[q.namespace]}_{q.localname}", mem[0][1])][d] = int(el.text)

labels = {}
for ll in etree.parse(str(RAW / f"{P}_lab-ko.xml")).iter("{%s}labelLink" % NS["link"]):
    locs = {x.get(XL+"label"): x.get(XL+"href").split("#")[1] for x in ll.findall("link:loc", NS)}
    labs = {x.get(XL+"label"): x.text for x in ll.findall("link:label", NS) if x.get(XL+"role").endswith("/label")}
    for a in ll.findall("link:labelArc", NS):
        f = locs.get(a.get(XL+"from")); t = labs.get(a.get(XL+"to"))
        if f and t: labels.setdefault(f, t)

rows = []
cal = etree.parse(str(RAW / f"{P}_cal.xml"))
for cl in cal.iter("{%s}calculationLink" % NS["link"]):
    code = cl.get(XL+"role").split("role-")[-1]; stmt, scope, member = ROLES[code]
    locs = {x.get(XL+"label"): x.get(XL+"href").split("#")[1] for x in cl.findall("link:loc", NS)}
    kids = collections.defaultdict(list)
    for a in cl.findall("link:calculationArc", NS):
        kids[locs[a.get(XL+"from")]].append((locs[a.get(XL+"to")], float(a.get("weight"))))
    for parent, ch in kids.items():
        pv = facts.get((parent, member), {})
        for d in sorted(pv):
            s = sum(facts.get((c, member), {}).get(d, 0) * w for c, w in ch)
            diff = pv[d] - s
            rows.append({"재무제표": stmt, "구분": scope, "기준일": d, "합계계정": labels.get(parent, parent),
                         "concept": parent, "보고값(원)": pv[d], "자식합계(원)": int(s), "차이(원)": int(diff),
                         "판정": "일치" if abs(diff) < 1e6 else "불일치",
                         "자식계정": "; ".join(f"{'+' if w > 0 else '-'}{labels.get(c, c)}" for c, w in ch)})
df = pd.DataFrame(rows)
df.to_csv(ROOT / "data/processed/calc_validation.csv", index=False, encoding="utf-8-sig")
print(df.groupby(["재무제표", "구분", "판정"]).size().to_string())
bad = df[df["판정"] == "불일치"]
pd.set_option("display.width", 250); pd.set_option("display.max_colwidth", 120)
print(bad[["재무제표", "구분", "기준일", "합계계정", "보고값(원)", "자식합계(원)", "차이(원)"]].assign(
    **{c: lambda x, c=c: (x[c] / 1e8).round(1) for c in ["보고값(원)", "자식합계(원)", "차이(원)"]}).to_string())
