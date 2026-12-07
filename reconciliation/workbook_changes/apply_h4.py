"""Apply audit finding H4 (CEM Table 1 columns for gold and silver) via LibreOffice, keeping charts.
Usage: python3 apply_h4.py <in.xlsx> <out.xlsx>
Also folds in the label fix on 5_Corr_HedgingSets!B9 (Electricity is no longer a separate hedging set, see H3).
Red-team tests: SILVER and GOLD are temporarily mapped to Other in 7_Buckets to prove both checks fire.
"""
import sys, uno, datetime
from com.sun.star.beans import PropertyValue

src, dst = sys.argv[1], sys.argv[2]
ctx = uno.getComponentContext()
rc = ctx.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", ctx).resolve(
    "uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext")
desktop = rc.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", rc)


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(src), "_blank", 0, (pv("Hidden", True),))
S = doc.Sheets
today = (datetime.date(2026, 12, 7) - datetime.date(1899, 12, 30)).days
FIRST, LAST = 5, 5204          # 10_CEM trade rows
cem = S.getByName("10_CEM")
cmp_ = S.getByName("11_Comparison")
gov = S.getByName("12_Governance")


def snapshot():
    doc.calculateAll()
    return {"cem": {cmp_.getCellRangeByName(f"A{r}").String: cmp_.getCellRangeByName(f"I{r}").Value
                    for r in range(5, 143)},
            "sa": {cmp_.getCellRangeByName(f"A{r}").String: cmp_.getCellRangeByName(f"B{r}").Value
                   for r in range(5, 143)},
            "cem_total": cmp_.getCellRangeByName("I143").Value,
            "sa_total": cmp_.getCellRangeByName("B143").Value}


def errors():
    out = []
    for i in range(S.Count):
        sh = S.getByIndex(i)
        a = sh.queryFormulaCells(4).getRangeAddressesAsString()
        if a:
            out.append((sh.Name, a[:80]))
    return out


def charts():
    return sum(S.getByIndex(i).Charts.Count for i in range(S.Count))


before = snapshot()
print("BEFORE charts", charts(), "errors", errors(), "CEM EAD", round(before["cem_total"], 2),
      "SA-CCR EAD", round(before["sa_total"], 2))

# 1. 7_Buckets: PM conversion factors (Table 1, 'Precious metals (except gold)') and the underlier mapping
bk = S.getByName("7_Buckets")
for r, (key, mat, ccf) in zip(range(20, 23), [("PM_1", 1, 0.07), ("PM_2", 2, 0.07), ("PM_3", 3, 0.08)]):
    for c in range(4):
        bk.getCellByPosition(c, r).CellStyle = bk.getCellByPosition(c, 19).CellStyle
        bk.getCellByPosition(c, r).NumberFormat = bk.getCellByPosition(c, 19).NumberFormat
    bk.getCellByPosition(0, r).String = key
    bk.getCellByPosition(1, r).String = "Precious metals (except gold)"
    bk.getCellByPosition(2, r).Value = mat
    bk.getCellByPosition(3, r).Value = ccf
bk.getCellRangeByName("A25").String = ("CEM commodity mapping to Table 1 columns, 12 CFR 217.34(b)(1)(ii)(C) and Table 1. "
                                       "Underliers not listed use the 'Other' column (CO).")
bk.getCellRangeByName("A25").CellStyle = bk.getCellRangeByName("A4").CellStyle
for c, h in enumerate(["Underlier (2_Subledger K)", "CEM CCF Key prefix", "Table 1 column"]):
    cell = bk.getCellByPosition(c, 26)
    cell.CellStyle = bk.getCellByPosition(c, 5).CellStyle
    cell.String = h
maprows = [("GOLD", "FX", "Foreign exchange rate and gold"),
           ("SILVER", "PM", "Precious metals (except gold)"),
           ("PLATINUM", "PM", "Precious metals (except gold)"),
           ("PALLADIUM", "PM", "Precious metals (except gold)"),
           ("COPPER", "CO", "Other (base metal)")]
for i, row in enumerate(maprows):
    for c, v in enumerate(row):
        cell = bk.getCellByPosition(c, 27 + i)
        cell.CellStyle = bk.getCellByPosition(c, 6).CellStyle
        cell.String = v
MAP = "$'7_Buckets'.$A$28:$B$40"

# 2. 10_CEM: new column L (Table 1 column prefix) and re-point the commodity branch of the CCF key
hdr = cem.getCellRangeByName("L4")
hdr.String = "CEM Table 1 Column"
hdr.CellStyle = cem.getCellRangeByName("K4").CellStyle
cem.Columns.getByIndex(11).Width = cem.Columns.getByIndex(6).Width
for r in range(FIRST, LAST + 1):
    sr = r - 1
    l = cem.getCellRangeByName(f"L{r}")
    l.CellStyle = cem.getCellRangeByName(f"G{r}").CellStyle
    l.setFormula(f"=IF(C{r}=\"Commodity\";IFERROR(VLOOKUP($'2_Subledger'.K{sr};{MAP};2;0);\"CO\");\"\")")
    g = cem.getCellRangeByName(f"G{r}")
    f = g.getFormula()
    old = f'"CO_"&F{r}'
    assert old in f, (r, f)
    g.setFormula(f.replace(old, f'L{r}&"_"&F{r}'))
    h = cem.getCellRangeByName(f"H{r}")
    hf = h.getFormula()
    assert "$A$7:$D$20" in hf, (r, hf)
    h.setFormula(hf.replace("$A$7:$D$20", "$A$7:$D$23"))
cem.getCellRangeByName("A2").String = (cem.getCellRangeByName("A2").String +
                                       " Commodity CCFs follow Table 1 to 217.34: gold in the FX and gold column, "
                                       "silver in precious metals (except gold), other commodities in Other.")

# 3. 5_Corr_HedgingSets label (Electricity no longer a separate hedging set, H3)
cr = S.getByName("5_Corr_HedgingSets")
cr.getCellRangeByName("B9").String = ("By category: Energy (including electricity), Metal, Agricultural, Other "
                                      "(217.132(c)(2)(iii)(E))")

# 4. Governance checks, with control values held here (independent of 7_Buckets)
gov.Rows.insertByIndex(32, 6)
for r in range(32, 38):
    for c in range(4):
        gov.getCellByPosition(c, r).CellStyle = gov.getCellByPosition(c, 26).CellStyle
SL_K = "$'2_Subledger'.$K$4:$K$5203"
CEM_G = "$'10_CEM'.$G$5:$G$5204"
CEM_D = "$'10_CEM'.$D$5:$D$5204"
CEM_F = "$'10_CEM'.$F$5:$F$5204"
CEM_I = "$'10_CEM'.$I$5:$I$5204"
gov.getCellByPosition(0, 32).String = ("CEM: gold and silver trades not on their Table 1 column per control list (count; "
                                       "217.34 Table 1)")
gov.getCellByPosition(1, 32).Value = 0
gov.getCellByPosition(2, 32).setFormula(
    f"=SUMPRODUCT(({SL_K}=$B$35)*(LEFT({CEM_G};2)<>$C$35))+SUMPRODUCT(({SL_K}=$B$36)*(LEFT({CEM_G};2)<>$C$36))")
gov.getCellByPosition(3, 32).setFormula("=IF(C33=B33;\"PASS\";\"REVIEW\")")
gov.getCellByPosition(0, 33).String = ("CEM: gold and silver gross add-on re-performed from control CCFs "
                                       "(difference, USD; tolerance 1)")
gov.getCellByPosition(1, 33).Value = 0


def reperf(row_u, row_c):
    fac = f"(({CEM_F}=1)*$B${row_c}+({CEM_F}=2)*$C${row_c}+({CEM_F}=3)*$D${row_c})"
    return f"SUMPRODUCT(({SL_K}=$B${row_u})*({CEM_I}-{CEM_D}*{fac}))"


gov.getCellByPosition(2, 33).setFormula(f"={reperf(35, 37)}+{reperf(36, 38)}")
gov.getCellByPosition(3, 33).setFormula("=IF(ABS(C34-B34)<1;\"PASS\";\"REVIEW\")")
gov.getCellByPosition(0, 34).String = "   Control: underlier and expected CEM CCF key prefix"
gov.getCellByPosition(1, 34).String = "GOLD"
gov.getCellByPosition(2, 34).String = "FX"
gov.getCellByPosition(1, 35).String = "SILVER"
gov.getCellByPosition(2, 35).String = "PM"
gov.getCellByPosition(0, 36).String = "   Control CCF, gold: FX and gold column (<=1y, 1-5y, >5y)"
gov.getCellByPosition(0, 37).String = "   Control CCF, silver: precious metals (except gold) column"
for c, v in enumerate([0.01, 0.05, 0.075]):
    gov.getCellByPosition(1 + c, 36).Value = v
for c, v in enumerate([0.07, 0.07, 0.08]):
    gov.getCellByPosition(1 + c, 37).Value = v

after = snapshot()
moved = {k: after["cem"][k] - before["cem"][k] for k in after["cem"] if abs(after["cem"][k] - before["cem"][k]) > 0.5}
sa_moved = [k for k in after["sa"] if abs(after["sa"][k] - before["sa"][k]) > 0.5]
d_total = after["cem_total"] - before["cem_total"]
print("AFTER CEM EAD", round(after["cem_total"], 2), "delta", round(d_total, 2), "netting sets moved", len(moved),
      "SA-CCR sets moved", len(sa_moved))
print("checks:", [(gov.getCellByPosition(2, r).Value, gov.getCellByPosition(3, r).String) for r in (32, 33)])

# 5. Exception log and change control
ex = S.getByName("13_ExceptionLog")
r = 12
for c in range(8):
    ex.getCellByPosition(c, r).CellStyle = ex.getCellByPosition(c, r - 1).CellStyle
    ex.getCellByPosition(c, r).NumberFormat = ex.getCellByPosition(c, r - 1).NumberFormat
vals = ["EX-009", None, "10_CEM!G:H, L; 7_Buckets A21:D23, A25:C32; 5_Corr_HedgingSets!B9",
        "Audit finding H4. CEM applied the 'Other' commodity conversion factors to every commodity trade. Table 1 to "
        "217.34 puts gold in the 'Foreign exchange rate and gold' column and silver (and other precious metals except "
        "gold) in its own column; only base metals, energy, agricultural and freight take 'Other'. Underliers now map to "
        "the Table 1 column through 7_Buckets A28:B32 (copper stays in Other). Precious metals (except gold) CCFs added "
        f"as PM_1 to PM_3. CEM EAD changes by {d_total/1e6:+.2f}m across {len(moved)} netting sets; SA-CCR unchanged. "
        "Also corrected the 5_Corr_HedgingSets label, which still listed Electricity as a separate hedging set (H3).",
        "High", "Model Owner", "Closed (mapping corrected)", "None"]
for c, v in enumerate(vals):
    if c == 1:
        ex.getCellByPosition(c, r).Value = today
    else:
        ex.getCellByPosition(c, r).String = v
cc = S.getByName("14_ChangeControl")
r = 8
for c in range(5):
    cc.getCellByPosition(c, r).CellStyle = cc.getCellByPosition(c, r - 1).CellStyle
    cc.getCellByPosition(c, r).NumberFormat = cc.getCellByPosition(c, r - 1).NumberFormat
cc.getCellByPosition(0, r).String = "1.4"
cc.getCellByPosition(1, r).Value = today
cc.getCellByPosition(2, r).String = "Model Owner"
cc.getCellByPosition(3, r).String = (
    "Audit finding H4: 7_Buckets rows 21 to 23 (PM CCFs) and A25:C32 (underlier to Table 1 column map); 10_CEM column L "
    "and CCF key and lookup range re-pointed; 12_Governance rows 33 to 38 (mapping check, re-performance check, control "
    "values); 5_Corr_HedgingSets B9 label; exception EX-009.")
cc.getCellByPosition(4, r).String = "Pending"

# 6. Red-team tests
mp = {k: bk.getCellRangeByName(f"B{28+i}") for i, k in enumerate(["GOLD", "SILVER"])}
orig = {k: c.String for k, c in mp.items()}
res = {}
for k in ("SILVER", "GOLD"):
    mp[k].String = "CO"
    doc.calculateAll()
    res[k] = [(gov.getCellByPosition(2, r).Value, gov.getCellByPosition(3, r).String) for r in (32, 33)]
    mp[k].String = orig[k]
doc.calculateAll()
final = [(gov.getCellByPosition(2, r).Value, gov.getCellByPosition(3, r).String) for r in (32, 33)]
print("red-team (mapping broken):", res)
print("restored:", final)
print("AFTER charts", charts(), "errors", errors(), "CEM EAD", round(snapshot()["cem_total"], 2))
print("moved:", {k: round(v, 2) for k, v in moved.items()})
for i in range(S.Count):
    sh = S.getByIndex(i)
    if sh.Name == "0_README":
        for rr in range(60):
            t = sh.getCellByPosition(0, rr).String
            if "1.3" in t or "v1." in t:
                print("README mentions version:", rr + 1, t[:120])

doc.storeToURL(uno.systemPathToFileUrl(dst), (pv("FilterName", "Calc MS Excel 2007 XML"),))
doc.close(True)
print("saved", dst)
