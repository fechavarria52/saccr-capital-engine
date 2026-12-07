"""Apply audit finding H1 to the workbook via LibreOffice (keeps charts).
Usage: python3 apply_h1.py <in.xlsx> <out.xlsx>   (soffice must be listening on port 2002)
"""
import sys, uno, datetime
from com.sun.star.beans import PropertyValue

src, dst = sys.argv[1], sys.argv[2]
ctx = uno.getComponentContext()
resolver = ctx.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", ctx)
rc = resolver.resolve("uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext")
desktop = rc.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", rc)


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(src), "_blank", 0, (pv("Hidden", True),))
S = doc.Sheets
ce = S.getByName("8_CalcEngine")
FIRST, LAST = 3, 5202  # zero-based rows for sheet rows 4..5203

# 1. New columns AJ (Start Date Adj) and AK (Start Flag) in the calculation layer
ce.getCellByPosition(35, 2).String = "Start Date (Adj)"
ce.getCellByPosition(36, 2).String = "Start Flag"
# copy header + body styles from column AI
ce.getCellRangeByName("AJ3:AK3").CellStyle = ce.getCellRangeByName("AI3").CellStyle
for col in ("AJ", "AK"):
    ce.getCellRangeByName(f"{col}4:{col}5203").CellStyle = ce.getCellRangeByName("AI4").CellStyle
adj = ce.getCellRangeByName("AJ4:AJ5203")
adj.setFormulaArray if False else None
# formulas (LibreOffice syntax)
f_adj = [[f"=IF($'2_Subledger'.O{r}>$'2_Subledger'.P{r};$'1_Calibration'.$B$5;$'2_Subledger'.O{r})"] for r in range(4, 5204)]
f_flag = [[f"=IF($'2_Subledger'.O{r}>$'2_Subledger'.P{r};\"START>MATURITY\";\"OK\")"] for r in range(4, 5204)]
ce.getCellRangeByName("AJ4:AJ5203").setFormulaArray(tuple(tuple(x) for x in f_adj)) if False else None
for i, r in enumerate(range(4, 5204)):
    ce.getCellByPosition(35, 3 + i).setFormula(f_adj[i][0])
    ce.getCellByPosition(36, 3 + i).setFormula(f_flag[i][0])
# date number format for AJ
nf = doc.NumberFormats
loc = uno.createUnoStruct("com.sun.star.lang.Locale")
key = nf.queryKey("YYYY-MM-DD", loc, False)
if key == -1:
    key = nf.addNew("YYYY-MM-DD", loc)
adj.NumberFormat = key

# 2. Repoint Start (yrs) to the adjusted date
for i, r in enumerate(range(4, 5204)):
    ce.getCellByPosition(17, 3 + i).setFormula(f"=MAX(0;($AJ{r}-$'1_Calibration'.$B$5)/365.25)")

# 3. Governance control row (insert after row 22 so the spacer before section C stays)
gov = S.getByName("12_Governance")
gov.Rows.insertByIndex(22, 1)
for col in range(0, 4):
    gov.getCellByPosition(col, 22).CellStyle = gov.getCellByPosition(col, 21).CellStyle
gov.getCellByPosition(0, 22).String = "Start date <= maturity date (breaches; adjusted to report date in 8_CalcEngine AJ, see EX-006)"
gov.getCellByPosition(1, 22).Value = 0
gov.getCellByPosition(2, 22).setFormula("=COUNTIF($'8_CalcEngine'.AK4:AK5203;\"START>MATURITY\")")
gov.getCellByPosition(3, 22).setFormula("=IF(C23=B23;\"PASS\";\"REVIEW\")")

# 4. Exception log entry
epoch = datetime.date(1899, 12, 30)
today = (datetime.date(2026, 12, 7) - epoch).days
ex = S.getByName("13_ExceptionLog")
r = 9  # zero-based row 10
for col in range(0, 8):
    ex.getCellByPosition(col, r).CellStyle = ex.getCellByPosition(col, r - 1).CellStyle
    ex.getCellByPosition(col, r).NumberFormat = ex.getCellByPosition(col, r - 1).NumberFormat
ex.getCellByPosition(0, r).String = "EX-006"
ex.getCellByPosition(1, r).Value = today
ex.getCellByPosition(2, r).String = "2_Subledger!O:P; 8_CalcEngine!AJ:AK"
ex.getCellByPosition(3, r).String = (
    "Audit finding H1. 105 of 5,200 trades have a Start Date after their Maturity Date (82 at report date + 365 days, "
    "23 at +182 days; 69 are interest rate or credit, where it gives a negative supervisory duration and flips the sign "
    "of the effective notional). Source data left unchanged. 8_CalcEngine!AJ applies an ASSUMPTION that these trades are "
    "spot-start (start = report date); AK flags them. In production each would need to be checked as a possible failed "
    "or mis-booked trade before the assumption is accepted.")
ex.getCellByPosition(4, r).String = "High"
ex.getCellByPosition(5, r).String = "Model Owner"
ex.getCellByPosition(6, r).String = "Open (assumption applied)"
ex.getCellByPosition(7, r).String = "Confirm each of the 105 trades with Trade Support, then correct the source start dates"

# 5. Change control entry
cc = S.getByName("14_ChangeControl")
r = 5
for col in range(0, 5):
    cc.getCellByPosition(col, r).CellStyle = cc.getCellByPosition(col, r - 1).CellStyle
    cc.getCellByPosition(col, r).NumberFormat = cc.getCellByPosition(col, r - 1).NumberFormat
cc.getCellByPosition(0, r).String = "1.1"
cc.getCellByPosition(1, r).Value = today
cc.getCellByPosition(2, r).String = "Model Owner"
cc.getCellByPosition(3, r).String = (
    "Audit finding H1: added 8_CalcEngine columns AJ (Start Date Adj) and AK (Start Flag); Start (yrs) in column R now "
    "reads AJ. 2_Subledger unchanged. Added 12_Governance start-before-maturity check and exception EX-006.")
cc.getCellByPosition(4, r).String = "Pending"

doc.calculateAll()
doc.storeToURL(uno.systemPathToFileUrl(dst), (pv("FilterName", "Calc MS Excel 2007 XML"),))
doc.close(True)
print("saved", dst)
