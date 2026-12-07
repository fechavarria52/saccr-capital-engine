"""Apply audit finding H2 (MPOR floor on own-account CCP trades) via LibreOffice, keeping charts.
Usage: python3 apply_h2.py <in.xlsx> <out.xlsx>   (soffice listening on port 2002)
Includes a red-team test: floor temporarily set to 5 to prove the checks fire, then restored.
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
epoch = datetime.date(1899, 12, 30)
today = (datetime.date(2026, 12, 7) - epoch).days


def copy_style(ws, src_addr, dst_addr):
    ws.getCellRangeByName(dst_addr).CellStyle = ws.getCellRangeByName(src_addr).CellStyle


# 1. Calibration: the two MPOR floors as parameters (no hardcoding in formulas)
cal = S.getByName("1_Calibration")
for r in (14, 15):  # zero-based rows 15, 16
    for c in range(3):
        cal.getCellByPosition(c, r).CellStyle = cal.getCellByPosition(c, 9).CellStyle
cal.getCellRangeByName("A15").String = "MPOR floor, not client-facing (business days)"
cal.getCellRangeByName("B15").Value = 10
cal.getCellRangeByName("C15").String = ("§217.132(c)(9)(iv)(A)(2)(i), daily re-margining (10 + 1 - 1). Applies to bilateral trades "
                                        "and own-account trades with a CCP/QCCP")
cal.getCellRangeByName("A16").String = "MPOR floor, client-facing (business days)"
cal.getCellRangeByName("B16").Value = 5
cal.getCellRangeByName("C16").String = ("§217.132(c)(9)(iv)(A)(2)(ii). Only for the clearing member's exposure to its client; "
                                        "no such trades are booked in 2_Subledger")

# 2. Calc engine: MPOR Applied (AL) and flag (AM); maturity factor reads AL
ce = S.getByName("8_CalcEngine")
ce.getCellRangeByName("AL3").String = "MPOR Applied"
ce.getCellRangeByName("AM3").String = "MPOR Floor Flag"
copy_style(ce, "AI3", "AL3:AM3")
copy_style(ce, "AI4", "AL4:AM5203")
ce.getCellRangeByName("Q3").String = "MPOR (booked)"
for i, r in enumerate(range(4, 5204)):
    row = 3 + i
    ce.getCellByPosition(37, row).setFormula(f"=IF(P{r}=1;MAX(Q{r};$'1_Calibration'.$B$15);Q{r})")
    ce.getCellByPosition(38, row).setFormula(
        f"=IF(P{r}<>1;\"N/A UNMARGINED\";IF(AL{r}>Q{r};\"FLOORED TO \"&AL{r};\"OK\"))")
    ce.getCellByPosition(27, row).setFormula(
        f"=IF(P{r}=1;1.5*SQRT(AL{r}/$'1_Calibration'.$B$8);SQRT(MIN(T{r};1)/1))")

# 3. Netting set MPOR column shows the applied MPOR (was hardcoded input)
ns = S.getByName("9_NettingSet")
ns.getCellRangeByName("D4").String = "MPOR (applied)"
for r in range(5, 143):
    ns.getCellByPosition(3, r - 1).setFormula(
        f"=MAXIFS($'8_CalcEngine'.$AL$4:$AL$5203;$'8_CalcEngine'.$B$4:$B$5203;A{r})")

# 4. 6_MPOR_MF labels and citation
mf = S.getByName("6_MPOR_MF")
for a in ("A2", "A3"):
    mf.getCellRangeByName(a).String = mf.getCellRangeByName(a).String.replace(
        "217.132(b)(2)(ii)(A) (collateral holding periods / MPOR)",
        "217.132(c)(9)(iv)(A)(2) (MPOR floors)")
mf.getCellRangeByName("A6").String = "Margined, client-facing derivative transaction (clearing member to its client)"
mf.getCellRangeByName("A7").String = "Margined, not client-facing (bilateral, and own-account trades with a CCP/QCCP)"
mf.getCellRangeByName("A10").String = (
    "Own-account trades with a CCP are cleared transactions (§217.2, cleared transaction (1)(i)) and so cannot be "
    "client-facing; the 10-day floor applies. The 5-day floor for cleared trades was in the 2019 proposal only "
    "(85 FR 4387 fn 103; 4388). Applied in 8_CalcEngine!AL from 1_Calibration!B15:B16.")

# 5. Governance checks (insert 4 rows after row 23). Checks test against the regulatory value held in
#    12_Governance!B24 (control constant), independent of the 1_Calibration parameter they police.
gov = S.getByName("12_Governance")
gov.Rows.insertByIndex(23, 4)
for rr in range(23, 27):
    for c in range(4):
        gov.getCellByPosition(c, rr).CellStyle = gov.getCellByPosition(c, 22).CellStyle
rows = [
    ("MPOR floor parameter 1_Calibration!B15 equals the §217.132(c)(9)(iv)(A)(2)(i) floor (10 bd, daily re-margining)", 10,
     "=$'1_Calibration'.$B$15"),
    ("Cleared trades with MPOR applied below the 10-day floor (count)", 0,
     "=COUNTIFS($'2_Subledger'.W4:W5203;1;$'8_CalcEngine'.AL4:AL5203;\"<\"&$B$24)"),
    ("Margined trades below the 10-day floor, i.e. on the 5-day client-facing floor (none booked as client-facing)", 0,
     "=COUNTIFS($'8_CalcEngine'.P4:P5203;1;$'8_CalcEngine'.AL4:AL5203;\"<\"&$B$24)"),
    ("Trades floored above booked MPOR (count; expected 608 CCP trades, see EX-007)", 608,
     "=COUNTIF($'8_CalcEngine'.AM4:AM5203;\"FLOORED*\")"),
]
for k, (label, exp, f) in enumerate(rows):
    r = 23 + k
    gov.getCellByPosition(0, r).String = label
    gov.getCellByPosition(1, r).Value = exp
    gov.getCellByPosition(2, r).setFormula(f)
    gov.getCellByPosition(3, r).setFormula(f"=IF(C{r+1}=B{r+1};\"PASS\";\"REVIEW\")")

# 6. Exception log and change control
ex = S.getByName("13_ExceptionLog")
r = 10
for c in range(8):
    ex.getCellByPosition(c, r).CellStyle = ex.getCellByPosition(c, r - 1).CellStyle
    ex.getCellByPosition(c, r).NumberFormat = ex.getCellByPosition(c, r - 1).NumberFormat
vals = ["EX-007", None, "2_Subledger!X; 8_CalcEngine!AL:AM; 6_MPOR_MF",
        "Audit finding H2. 608 own-account trades with CCPs (16 netting sets) were booked at the 5-day MPOR, which "
        "the final rule limits to client-facing derivative transactions; own-account cleared trades take the 10-day "
        "floor (§217.132(c)(9)(iv)(A)(2)(i); §217.2; 85 FR 4387-4388). Booked value kept in 2_Subledger; floor applied "
        "in 8_CalcEngine!AL. Data gaps: no field for re-margining periodicity (daily assumed), margin disputes "
        "(doubling under (A)(3) untested) or illiquid collateral (20-day trigger under (A)(2)(iii) untested).",
        "High", "Model Owner", "Closed (floor applied)", "Add re-margin periodicity and dispute fields to the sub-ledger feed"]
for c, v in enumerate(vals):
    if c == 1:
        ex.getCellByPosition(c, r).Value = today
    else:
        ex.getCellByPosition(c, r).String = v
cc = S.getByName("14_ChangeControl")
r = 6
for c in range(5):
    cc.getCellByPosition(c, r).CellStyle = cc.getCellByPosition(c, r - 1).CellStyle
    cc.getCellByPosition(c, r).NumberFormat = cc.getCellByPosition(c, r - 1).NumberFormat
cc.getCellByPosition(0, r).String = "1.2"
cc.getCellByPosition(1, r).Value = today
cc.getCellByPosition(2, r).String = "Model Owner"
cc.getCellByPosition(3, r).String = (
    "Audit finding H2: MPOR floors added to 1_Calibration B15:B16; 8_CalcEngine AL (MPOR Applied) and AM (flag); "
    "maturity factor AB now reads AL; 9_NettingSet D shows applied MPOR; 6_MPOR_MF relabelled and citation corrected; "
    "four 12_Governance checks; exception EX-007.")
cc.getCellByPosition(4, r).String = "Pending"

# 7. Red-team test: set floor to 5, confirm checks fire, then restore
doc.calculateAll()
base = [gov.getCellByPosition(2, 23 + k).Value for k in range(4)]
cal.getCellRangeByName("B15").Value = 5
doc.calculateAll()
broken = [gov.getCellByPosition(2, 23 + k).Value for k in range(4)]
status = [gov.getCellByPosition(3, 23 + k).String for k in range(4)]
cal.getCellRangeByName("B15").Value = 10
doc.calculateAll()
print("checks at floor 10:", base)
print("checks at floor 5 (red-team):", broken, status)

doc.storeToURL(uno.systemPathToFileUrl(dst), (pv("FilterName", "Calc MS Excel 2007 XML"),))
doc.close(True)
print("saved", dst)
