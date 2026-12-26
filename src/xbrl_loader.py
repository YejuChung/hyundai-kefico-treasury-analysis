"""DART XBRL 공통 로더: 팩트·라벨·표시순서"""
import collections, pathlib
from lxml import etree

ROOT = pathlib.Path(__file__).resolve().parents[1]
RAW = ROOT / "data/raw"; P = "entity00152455_2025-12-31"
NS = {"xbrli": "http://www.xbrl.org/2003/instance", "xbrldi": "http://xbrl.org/2006/xbrldi",
      "link": "http://www.xbrl.org/2003/linkbase"}
XL = "{http://www.w3.org/1999/xlink}"
AXIS = "ifrs-full:ConsolidatedAndSeparateFinancialStatementsAxis"
CONS, SEP = "ifrs-full:ConsolidatedMember", "ifrs-full:SeparateMember"
YEARS = ["2023-12-31", "2024-12-31", "2025-12-31"]

def load():
    inst = etree.parse(str(RAW / f"{P}.xbrl"))
    ctx = {}
    for c in inst.findall(".//xbrli:context", NS):
        mem = tuple(sorted((m.get("dimension"), m.text) for m in c.findall(".//xbrldi:explicitMember", NS)))
        i = c.find(".//xbrli:instant", NS); e = c.find(".//xbrli:endDate", NS)
        ctx[c.get("id")] = (mem, "I" if i is not None else "D", (i if i is not None else e).text)
    rev = {v: k for k, v in inst.getroot().nsmap.items()}
    facts = collections.defaultdict(dict)  # (concept, member) -> {date: 억원}
    for el in inst.getroot():
        cr = el.get("contextRef")
        if cr is None or not (el.text or "").lstrip("-").isdigit(): continue
        mem, kind, d = ctx[cr]
        if len(mem) == 1 and mem[0][0] == AXIS:
            q = etree.QName(el)
            facts[(f"{rev[q.namespace]}_{q.localname}", mem[0][1])][d] = int(el.text) / 1e8
    labels = {}
    for ll in etree.parse(str(RAW / f"{P}_lab-ko.xml")).iter("{%s}labelLink" % NS["link"]):
        locs = {x.get(XL+"label"): x.get(XL+"href").split("#")[1] for x in ll.findall("link:loc", NS)}
        labs = {x.get(XL+"label"): x.text for x in ll.findall("link:label", NS) if x.get(XL+"role").endswith("/label")}
        for a in ll.findall("link:labelArc", NS):
            f = locs.get(a.get(XL+"from")); t = labs.get(a.get(XL+"to"))
            if f and t: labels.setdefault(f, t)
    return facts, labels

def statement(role, member, facts, labels):
    pre = etree.parse(str(RAW / f"{P}_pre.xml"))
    for pl in pre.iter("{%s}presentationLink" % NS["link"]):
        if not pl.get(XL+"role").endswith(role): continue
        locs = {x.get(XL+"label"): x.get(XL+"href").split("#")[1] for x in pl.findall("link:loc", NS)}
        ch = collections.defaultdict(list); kids = set()
        for a in pl.findall("link:presentationArc", NS):
            f, t = locs[a.get(XL+"from")], locs[a.get(XL+"to")]
            ch[f].append((float(a.get("order")), t)); kids.add(t)
        rows = []
        def walk(n, d):
            v = facts.get((n, member))
            if v and any(y in v for y in YEARS):
                rows.append((d, labels.get(n, n).lstrip("0123456789IVX. "), n, [v.get(y) for y in YEARS]))
            for _, t in sorted(ch[n]): walk(t, d + 1)
        for r in [x for x in ch if x not in kids]: walk(r, 0)
        return rows

Q3 = "entity00152455_2026-09-30"

def load_period(prefix=Q3, member=CONS):
    """분기보고서 XBRL: (concept, (시작일, 종료일)) -> 억원. 시점 항목은 시작일 None"""
    inst = etree.parse(str(RAW / f"{prefix}.xbrl"))
    ctx = {}
    for c in inst.findall(".//xbrli:context", NS):
        mem = tuple(sorted((m.get("dimension"), m.text) for m in c.findall(".//xbrldi:explicitMember", NS)))
        i = c.find(".//xbrli:instant", NS)
        if i is not None:
            per = (None, i.text)
        else:
            per = (c.find(".//xbrli:startDate", NS).text, c.find(".//xbrli:endDate", NS).text)
        ctx[c.get("id")] = (mem, per)
    rev = {v: k for k, v in inst.getroot().nsmap.items()}
    out = {}
    for el in inst.getroot():
        cr = el.get("contextRef")
        if cr is None or not (el.text or "").lstrip("-").isdigit(): continue
        mem, per = ctx[cr]
        if mem == ((AXIS, member),):
            q = etree.QName(el)
            out[(f"{rev[q.namespace]}_{q.localname}", per)] = int(el.text) / 1e8
    return out
