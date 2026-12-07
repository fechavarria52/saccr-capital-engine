"""Apply audit finding H3 (Electricity inside the Energy hedging set) via LibreOffice, keeping charts.
Usage: python3 apply_h3.py <in.xlsx> <out.xlsx>
Red-team test: the Electricity mapping is temporarily set back to its own set to prove the check fires.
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

# 1. 3_SF: regulatory commodity hedging set per commodity type (column G)
sf = S.getByName("3_SF")
sf.getCellRangeByName("G4").String = "Commodity hedging set (§217.132(c)(2)(iii)(E))"
sf.getCellRangeByName("G4").CellStyle = sf.getCellRangeByName("F4").CellStyle
mapping = {"Commodity_Electricity": "Energy", "Commodity_Energy_OilGas": "Energy", "Commodity_Metals": "Metal",
           "Commodity_Agricultural": "Agricultural", "Commodity_Other": "Other"}
elec_row = None
for r in range(4, 22):
    key = sf.getCellByPosition(0, r).String
    if key in mapping:
        c = sf.getCellByPosition(6, r)
        c.CellStyle = sf.getCellByPosition(2, r).CellStyle
        c.String = mapping[key]
        if key == "Commodity_Electricity":
            elec_row = r
assert elec_row is not None

# 2. 8a_AddOnGrids: hedging-set keys use the regulatory category; first occurrence carries the amount
ag = S.getByName("8a_AddOnGrids")
LK = "$'3_SF'.$A$5:$G$22"
ag.getCellRangeByName("AN4").String = "NS|Hedging Set Key"
ag.getCellRangeByName("AX4").String = "NS|Hedging Set Key"
ag.getCellRangeByName("AY4").String = "Add-On (HS, first row of set)"
for r in range(5, 210):
    if ag.getCellRangeByName(f"AJ{r}").String:
        ag.getCellRangeByName(f"AN{r}").setFormula(f"=AJ{r}&\"|\"&VLOOKUP(\"Commodity_\"&AK{r};{LK};7;0)")
for r in range(5, 179):
    if ag.getCellRangeByName(f"AV{r}").String:
        ag.getCellRangeByName(f"AX{r}").setFormula(f"=AV{r}&\"|\"&VLOOKUP(\"Commodity_\"&AW{r};{LK};7;0)")
        ag.getCellRangeByName(f"AY{r}").setFormula(
            f"=IF(COUNTIF($AX$5:AX{r};AX{r})=1;SQRT(SUMIFS($AS$5:$AS$209;$AN$5:$AN$209;AX{r})^2"
            f"+SUMIFS($AT$5:$AT$209;$AN$5:$AN$209;AX{r}));0)")

# 3. Governance check (insert after the H2 block, row 27)
gov = S.getByName("12_Governance")
gov.Rows.insertByIndex(27, 1)
for c in range(4):
    gov.getCellByPosition(c, 27).CellStyle = gov.getCellByPosition(c, 26).CellStyle
gov.getCellByPosition(0, 27).String = ("Commodity hedging sets outside Energy, Metal, Agricultural, Other "
                                       "(count of grid rows; §217.132(c)(2)(iii)(E))")
gov.getCellByPosition(1, 27).Value = 0
# control list of permitted categories, held in governance (independent of 3_SF)
gov.Rows.insertByIndex(28, 4)
labels = ["Energy", "Metal", "Agricultural", "Other"]
for i, lab in enumerate(labels):
    r = 28 + i
    for c in range(4):
        gov.getCellByPosition(c, r).CellStyle = gov.getCellByPosition(c, 26).CellStyle
    gov.getCellByPosition(0, r).String = "   Permitted commodity hedging set (control list)" if i == 0 else ""
    gov.getCellByPosition(1, r).String = lab

gov.getCellByPosition(2, 27).setFormula(
    "=COUNTA($'8a_AddOnGrids'.AJ5:AJ209)"
    "-SUMPRODUCT(ISNUMBER(MATCH(MID($'8a_AddOnGrids'.AN5:AN209;FIND(\"|\";$'8a_AddOnGrids'.AN5:AN209)+1;50);"
    "$B$29:$B$32;0))*1)")
gov.getCellByPosition(3, 27).setFormula("=IF(C28=B28;\"PASS\";\"REVIEW\")")

# 4. Exception log and change control
ex = S.getByName("13_ExceptionLog")
r = 11
for c in range(8):
    ex.getCellByPosition(c, r).CellStyle = ex.getCellByPosition(c, r - 1).CellStyle
    ex.getCellByPosition(c, r).NumberFormat = ex.getCellByPosition(c, r - 1).NumberFormat
vals = ["EX-008", None, "8a_AddOnGrids!AN, AX:AY; 3_SF!G",
        "Audit finding H3. Electricity was aggregated as a fifth commodity hedging set. §217.132(c)(2)(iii)(E) allows "
        "four categories (energy, metal, agricultural, other) and the 2020 preamble says no more than four commodity "
        "hedging sets per netting set (85 FR 4379 area). Electricity now sits in the Energy hedging set as its own "
        "commodity type, keeping its 40% supervisory factor (Table 3). 6 of 11 netting sets with power trades also hold "
        "oil and gas and now aggregate together.",
        "High", "Model Owner", "Closed (mapping corrected)", "None"]
for c, v in enumerate(vals):
    if c == 1:
        ex.getCellByPosition(c, r).Value = today
    else:
        ex.getCellByPosition(c, r).String = v
cc = S.getByName("14_ChangeControl")
r = 7
for c in range(5):
    cc.getCellByPosition(c, r).CellStyle = cc.getCellByPosition(c, r - 1).CellStyle
    cc.getCellByPosition(c, r).NumberFormat = cc.getCellByPosition(c, r - 1).NumberFormat
cc.getCellByPosition(0, r).String = "1.3"
cc.getCellByPosition(1, r).Value = today
cc.getCellByPosition(2, r).String = "Model Owner"
cc.getCellByPosition(3, r).String = (
    "Audit finding H3: 3_SF column G maps each commodity type to its regulatory hedging set; 8a_AddOnGrids AN and AX "
    "keys use that set and AY counts each set once; 12_Governance check against a control list; exception EX-008.")
cc.getCellByPosition(4, r).String = "Pending"

# 5. Red-team test
doc.calculateAll()
ok = (gov.getCellByPosition(2, 27).Value, gov.getCellByPosition(3, 27).String)
sf.getCellByPosition(6, elec_row).String = "Electricity"
doc.calculateAll()
broken = (gov.getCellByPosition(2, 27).Value, gov.getCellByPosition(3, 27).String)
sf.getCellByPosition(6, elec_row).String = "Energy"
doc.calculateAll()
print("check correct mapping:", ok, "| check with Electricity split out (red-team):", broken)

doc.storeToURL(uno.systemPathToFileUrl(dst), (pv("FilterName", "Calc MS Excel 2007 XML"),))
doc.close(True)
print("saved", dst)
