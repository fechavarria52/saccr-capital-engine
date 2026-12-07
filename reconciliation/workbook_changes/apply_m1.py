"""Apply audit finding M1 (supervisory duration and unmargined maturity factor in business days) via LibreOffice.
Usage: python3 apply_m1.py <in.xlsx> <out.xlsx> <snapshots.json>
Rule: 12 CFR 217.132(c)(9)(ii)(A)(1), corrected formula at 85 FR 57961:
  duration = max{ (exp(-0.05*S/250) - exp(-0.05*E/250)) / 0.05 , 0.04 }, S and E in business days (S = 0 if start has passed).
Also (c)(9)(iv)(B): unmargined maturity factor = sqrt( min{M, 250} / 250 ), M in business days, floored at 10.
Business-day convention: Federal Reserve holiday calendar held in 1_Calibration F:G; count of business days in (report date, D].
Columns R, S, T are NOT changed (calendar-year measures also used by CEM, IR buckets and option delta; see M2, M4).
Red-team: each check is tripped on purpose and restored.
"""
import sys, json, datetime
import uno
from com.sun.star.beans import PropertyValue

src, dst, snapfile = sys.argv[1], sys.argv[2], sys.argv[3]
ctx = uno.getComponentContext()
rc = ctx.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", ctx).resolve(
    "uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext")
desktop = rc.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", rc)


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(src), "_blank", 0, (pv("Hidden", True),))
S = doc.Sheets
EPOCH = datetime.date(1899, 12, 30)
serial = lambda d: (d - EPOCH).days
today = serial(datetime.date(2026, 12, 7))
FIRST, LAST = 4, 5203
cal = S.getByName("1_Calibration"); ce = S.getByName("8_CalcEngine")
gov = S.getByName("12_Governance"); cmp_ = S.getByName("11_Comparison")


# ---- Federal Reserve holiday calendar (K.8): Saturday holidays are NOT moved to Friday, Sunday holidays move to Monday
def nth_weekday(y, m, wd, n):
    d = datetime.date(y, m, 1)
    d += datetime.timedelta(days=(wd - d.weekday()) % 7 + 7 * (n - 1))
    return d


def last_weekday(y, m, wd):
    d = datetime.date(y + (m == 12), m % 12 + 1, 1) - datetime.timedelta(days=1)
    return d - datetime.timedelta(days=(d.weekday() - wd) % 7)


def fed_holidays(y0, y1):
    out = []
    for y in range(y0, y1 + 1):
        fixed = [(datetime.date(y, 1, 1), "New Year's Day")]
        mov = [(nth_weekday(y, 1, 0, 3), "Birthday of Martin Luther King, Jr."),
               (nth_weekday(y, 2, 0, 3), "Washington's Birthday"), (last_weekday(y, 5, 0), "Memorial Day")]
        if y >= 2022:
            fixed.append((datetime.date(y, 6, 19), "Juneteenth National Independence Day"))
        fixed.append((datetime.date(y, 7, 4), "Independence Day"))
        mov += [(nth_weekday(y, 9, 0, 1), "Labor Day"), (nth_weekday(y, 10, 0, 2), "Columbus Day")]
        fixed.append((datetime.date(y, 11, 11), "Veterans Day"))
        mov.append((nth_weekday(y, 11, 3, 4), "Thanksgiving Day"))
        fixed.append((datetime.date(y, 12, 25), "Christmas Day"))
        for d, n in fixed:
            if d.weekday() == 5:
                continue                      # Saturday: Reserve Banks open the preceding Friday
            if d.weekday() == 6:
                d += datetime.timedelta(days=1)
            out.append((d, n))
        out += mov
    return sorted(out)


HOL = fed_holidays(2026, 2056)
H0, H1 = 5, 5 + len(HOL) - 1                  # rows on 1_Calibration, F:G
HOLR = f"$'1_Calibration'.$F${H0}:$F${H1}"
REP = "$'1_Calibration'.$B$5"
assert all(not cal.getCellByPosition(c, r).String for c in (5, 6) for r in range(0, H1 + 1)), "F:G not empty"


def snapshot():
    doc.calculateAll()
    return {"cem": {cmp_.getCellRangeByName(f"A{r}").String: cmp_.getCellRangeByName(f"I{r}").Value for r in range(5, 143)},
            "sa": {cmp_.getCellRangeByName(f"A{r}").String: cmp_.getCellRangeByName(f"B{r}").Value for r in range(5, 143)},
            "cem_total": cmp_.getCellRangeByName("I143").Value, "sa_total": cmp_.getCellRangeByName("B143").Value}


def errors():
    out = []
    for i in range(S.Count):
        sh = S.getByIndex(i); a = sh.queryFormulaCells(4).getRangeAddressesAsString()
        if a: out.append((sh.Name, a[:80]))
    return out


charts = lambda: sum(S.getByIndex(i).Charts.Count for i in range(S.Count))
before = snapshot()
print("BEFORE charts", charts(), "errors", errors(), "SA-CCR EAD", round(before["sa_total"], 2), "CEM EAD", round(before["cem_total"], 2))

# export pre-change trade-level data for the independent Python recompute
def col(sheet, letter, r0, r1):
    return [v[0] for v in sheet.getCellRangeByName(f"{letter}{r0}:{letter}{r1}").getDataArray()]
ns_ = S.getByName("9_NettingSet"); g8 = S.getByName("8a_AddOnGrids"); sl = S.getByName("2_Subledger")
pre = {"ce": {L: col(ce, L, FIRST, LAST) for L in ["B", "C", "F", "G", "P", "V", "W", "Y", "Z", "AA", "AB", "AC", "AG", "AH", "AI", "AJ", "AL"]},
       "sub_P": col(sl, "P", 4, 5203),
       "ns": {L: col(ns_, L, 5, 142) for L in ["A", "C", "H", "I", "R", "S", "T", "U"]},
       "params": {k: cal.getCellRangeByName(k).Value for k in ["B5", "B6", "B7", "B8", "B9", "B10", "B11"]},
       "grid": {"ir_key": col(g8, "C", 5, 755), "fx_key": col(g8, "L", 5, 758), "cr_key": col(g8, "R", 5, 418),
                "eq_key": col(g8, "AB", 5, 363), "co_key": col(g8, "AM", 5, 178), "co_hs": col(g8, "AN", 5, 209),
                "co_ns": col(g8, "AJ", 5, 209)}}

# ---- 1. 1_Calibration: parameters and holiday list
cal.Rows.insertByIndex(16, 3)
for r in range(16, 19):
    for c in range(4):
        cal.getCellByPosition(c, r).CellStyle = cal.getCellByPosition(c, 15).CellStyle
        cal.getCellByPosition(c, r).NumberFormat = cal.getCellByPosition(c, 15).NumberFormat
newp = [("Supervisory duration discount rate", 0.05, "§217.132(c)(9)(ii)(A)(1), 85 FR 57961 (corrected formula). Interest rate and credit derivatives only"),
        ("Supervisory duration floor", 0.04, "§217.132(c)(9)(ii)(A)(1): ten business days out of 250 (2020 preamble). Applies to interest rate and credit"),
        ("Unmargined maturity factor cap (business days)", 250, "§217.132(c)(9)(iv)(B): MF = sqrt(min{M, cap} / 250). M in business days, floored at B9")]
for i, (a, b, c) in enumerate(newp):
    cal.getCellByPosition(0, 16 + i).String = a
    cal.getCellByPosition(1, 16 + i).Value = b
    cal.getCellByPosition(2, 16 + i).String = c
cal.getCellRangeByName("B17").NumberFormat = cal.getCellRangeByName("B7").NumberFormat
cal.getCellRangeByName("B18").NumberFormat = cal.getCellRangeByName("B7").NumberFormat
cal.getCellRangeByName("B19").NumberFormat = cal.getCellRangeByName("B8").NumberFormat
cal.getCellRangeByName("C8").String = "for MPOR, supervisory duration and maturity factor (business days per year)"
cal.getCellRangeByName("C9").String = "min remaining maturity, unmargined (business days), §217.132(c)(9)(iv)(B)"
hdrF = cal.getCellRangeByName("F4"); hdrG = cal.getCellRangeByName("G4")
for h, t in ((hdrF, "Business-day holiday"), (hdrG, "Federal Reserve Banks holiday (K.8)")):
    h.CellStyle = cal.getCellRangeByName("A4").CellStyle; h.String = t
cal.getCellRangeByName("F3").String = ("Business days = Monday to Friday excluding these Federal Reserve Banks holidays (Saturday holidays "
                                       "are not moved to Friday; Sunday holidays move to Monday). Source: federalreserve.gov/aboutthefed/k8.htm")
cal.getCellRangeByName("F3").CellStyle = cal.getCellRangeByName("C5").CellStyle
for i, (d, n) in enumerate(HOL):
    a = cal.getCellByPosition(5, 4 + i); b = cal.getCellByPosition(6, 4 + i)
    a.CellStyle = cal.getCellRangeByName("B5").CellStyle; a.NumberFormat = cal.getCellRangeByName("B5").NumberFormat
    a.Value = serial(d); b.String = n
cal.Columns.getByIndex(5).Width = cal.Columns.getByIndex(1).Width
cal.Columns.getByIndex(6).Width = cal.Columns.getByIndex(2).Width // 2

# ---- 2. 8_CalcEngine: new columns AN:AQ, Y and AB re-pointed
heads = ["Start (bd)", "End (bd)", "Sup Duration flag", "Rem M (bd)"]
for k, h in enumerate(heads):
    c = ce.getCellByPosition(39 + k, 2)
    c.CellStyle = ce.getCellByPosition(38, 2).CellStyle; c.String = h
    ce.Columns.getByIndex(39 + k).Width = ce.Columns.getByIndex(38).Width
B8, B9 = "$'1_Calibration'.$B$8", "$'1_Calibration'.$B$9"
RATE, FLOOR, CAP = "$'1_Calibration'.$B$17", "$'1_Calibration'.$B$18", "$'1_Calibration'.$B$19"
for r in range(FIRST, LAST + 1):
    f = {39: f"=IF($AJ{r}>{REP};NETWORKDAYS({REP}+1;$AJ{r};{HOLR});0)",
         40: f"=IF($'2_Subledger'.P{r}>{REP};NETWORKDAYS({REP}+1;$'2_Subledger'.P{r};{HOLR});0)",
         41: (f"=IF(OR(C{r}=\"InterestRate\";C{r}=\"Credit\");IF((EXP(-{RATE}*AN{r}/{B8})-EXP(-{RATE}*AO{r}/{B8}))/{RATE}<{FLOOR};"
              f"\"FLOORED TO \"&{FLOOR};\"OK\");\"N/A\")"),
         42: f"=MAX(AO{r};{B9})"}
    for cidx, form in f.items():
        c = ce.getCellByPosition(cidx, r - 1)
        c.CellStyle = ce.getCellByPosition(37 if cidx != 41 else 38, r - 1).CellStyle
        c.setFormula(form)
    y = ce.getCellRangeByName(f"Y{r}")
    old = y.getFormula()
    assert old.startswith("=IF(OR(C") and "EXP(-0.05*R" in old, (r, old)
    y.setFormula(f"=IF(OR(C{r}=\"InterestRate\";C{r}=\"Credit\");MAX((EXP(-{RATE}*AN{r}/{B8})-EXP(-{RATE}*AO{r}/{B8}))/{RATE};{FLOOR});1)")
    ab = ce.getCellRangeByName(f"AB{r}")
    oab = ab.getFormula()
    assert oab.endswith(f"SQRT(MIN(T{r};1)/1))"), (r, oab)
    ab.setFormula(oab.replace(f"SQRT(MIN(T{r};1)/1)", f"SQRT(MIN(AQ{r};{CAP})/{B8})"))
ce.getCellRangeByName("R3").String = ce.getCellRangeByName("R3").String
note = ce.getCellRangeByName("A2")
note.String = (note.String + " M1: columns R, S and T are calendar-year measures (still used by remaining maturity, IR buckets, option delta and CEM). "
               "Supervisory duration (Y) and the unmargined maturity factor (AB) use business days from AN:AQ and the parameters in 1_Calibration B17:B19.")

# ---- 3. 12_Governance: checks with independent control values
gov.Rows.insertByIndex(38, 11)
for r in range(38, 49):
    for c in range(4):
        gov.getCellByPosition(c, r).CellStyle = gov.getCellByPosition(c, 26).CellStyle
CE = "$'8_CalcEngine'"
rng = lambda L: f"{CE}.${L}$4:${L}$5203"
SLP = "$'2_Subledger'.$P$4:$P$5203"
CAL = "$'1_Calibration'"
# sample control: count of business days from 31 Mar 2026 (exclusive) to 31 Dec 2026 (inclusive), computed independently in Python
ctrl_bd = sum(1 for k in range(1, 276) if (datetime.date(2026, 3, 31) + datetime.timedelta(days=k)).weekday() < 5
              and (datetime.date(2026, 3, 31) + datetime.timedelta(days=k)) not in {d for d, _ in HOL}
              and (datetime.date(2026, 3, 31) + datetime.timedelta(days=k)) <= datetime.date(2026, 12, 31))
RAW = f"(EXP(-$B$39*{rng('AN')}/$B$41)-EXP(-$B$39*{rng('AO')}/$B$41))/$B$39"
M = f"(({rng('AO')}+$B$43+ABS({rng('AO')}-$B$43))/2)"
rows = [
    ("Supervisory duration rate parameter (1_Calibration!B17) equals the control rate §217.132(c)(9)(ii)(A)(1)", 0.05, f"={CAL}.$B$17", "eq"),
    ("Supervisory duration floor parameter (1_Calibration!B18) equals the control floor (10 of 250 business days)", 0.04, f"={CAL}.$B$18", "eq"),
    ("Business days per year parameter (1_Calibration!B8) equals the control value 250", 250, f"={CAL}.$B$8", "eq"),
    ("Unmargined maturity factor cap parameter (1_Calibration!B19) equals the control cap, §217.132(c)(9)(iv)(B)", 250, f"={CAL}.$B$19", "eq"),
    ("Unmargined remaining maturity floor parameter (1_Calibration!B9) equals the control floor of 10 business days", 10, f"={CAL}.$B$9", "eq"),
    ("Interest rate and credit trades with supervisory duration below the control floor (count)", 0,
     f"=COUNTIFS({rng('C')};\"InterestRate\";{rng('Y')};\"<\"&($B$40-0.0000001))+COUNTIFS({rng('C')};\"Credit\";{rng('Y')};\"<\"&($B$40-0.0000001))", "z"),
    ("Supervisory duration re-performed from control values, all interest rate and credit trades (sum of absolute differences; tolerance 0.0001)", 0,
     f"=SUMPRODUCT((({rng('C')}=\"InterestRate\")+({rng('C')}=\"Credit\"))*ABS({rng('Y')}-(({RAW})+$B$40+ABS(({RAW})-$B$40))/2))", "tol4"),
    ("Unmargined maturity factor re-performed from control values (sum of absolute differences; tolerance 0.0001)", 0,
     f"=SUMPRODUCT(({rng('P')}<>1)*ABS({rng('AB')}-SQRT(({M}+$B$42-ABS({M}-$B$42))/2/$B$41)))", "tol4"),
    ("Business days from the report date to 31 Dec 2026 under the holiday list, control count from an independent calculation", ctrl_bd,
     f"=NETWORKDAYS({CAL}.$B$5+1;DATE(2026;12;31);{HOLR})", "eq"),
    ("Interest rate and credit trades over 365 days whose business days to end are outside 66% to 72% of calendar days (count)", 0,
     f"=SUMPRODUCT((({rng('C')}=\"InterestRate\")+({rng('C')}=\"Credit\"))*(({SLP}-{REP})>365)*((({rng('AO')}/({SLP}-{REP}+(({SLP}-{REP})<=0)))<0.66)+(({rng('AO')}/({SLP}-{REP}+(({SLP}-{REP})<=0)))>0.72)))", "z"),
    ("Holiday list ends in or after the year of the latest trade maturity (breach flag)", 0,
     f"=IF(YEAR(MAX({HOLR}))>=YEAR(MAX({SLP}));0;1)", "z"),
]
for i, (lab, exp, act, kind) in enumerate(rows):
    r = 38 + i; rr = r + 1
    gov.getCellByPosition(0, r).String = lab
    gov.getCellByPosition(1, r).Value = exp
    gov.getCellByPosition(2, r).setFormula(act)
    st = {"eq": f"=IF(ABS(C{rr}-B{rr})<0.0000001;\"PASS\";\"REVIEW\")", "z": f"=IF(C{rr}=B{rr};\"PASS\";\"REVIEW\")",
          "tol4": f"=IF(ABS(C{rr}-B{rr})<0.0001;\"PASS\";\"REVIEW\")"}[kind]
    gov.getCellByPosition(3, r).setFormula(st)
CHK = list(range(38, 49))
status = lambda: [gov.getCellByPosition(3, r).String for r in CHK]
after = snapshot()
print("checks after build:", status(), [round(gov.getCellByPosition(2, r).Value, 6) for r in CHK])

# ---- 4. impact
d_sa = after["sa_total"] - before["sa_total"]
sa_moved = {k: after["sa"][k] - before["sa"][k] for k in after["sa"] if abs(after["sa"][k] - before["sa"][k]) > 0.5}
cem_moved = [k for k in after["cem"] if abs(after["cem"][k] - before["cem"][k]) > 0.5]
print("AFTER SA-CCR EAD", round(after["sa_total"], 2), "delta", round(d_sa, 2), "netting sets moved", len(sa_moved),
      "| CEM EAD", round(after["cem_total"], 2), "CEM sets moved", len(cem_moved))
post = {"ce": {L: col(ce, L, FIRST, LAST) for L in ["Y", "Z", "AB", "AC", "AN", "AO", "AQ"]},
        "ns": {L: col(ns_, L, 5, 142) for L in ["A", "O", "P", "Q", "R", "S"]}}

# ---- 5. exception log and change control
ex = S.getByName("13_ExceptionLog"); cc = S.getByName("14_ChangeControl")
assert ex.getCellByPosition(0, 12).String == "EX-009" and not ex.getCellByPosition(0, 13).String, "EX log layout changed"
assert cc.getCellByPosition(0, 8).String == "1.4" and not cc.getCellByPosition(0, 9).String, "change control layout changed"
r = 13
for c in range(8):
    ex.getCellByPosition(c, r).CellStyle = ex.getCellByPosition(c, r - 1).CellStyle
    ex.getCellByPosition(c, r).NumberFormat = ex.getCellByPosition(c, r - 1).NumberFormat
vals = ["EX-010", None, "8_CalcEngine Y, AB, AN:AQ; 1_Calibration B17:B19, F4:G; 12_Governance rows 39 to 49",
        "Audit finding M1. Supervisory duration used calendar days / 365.25 for S and E, no 0.04 floor, and a hardcoded 0.05; the "
        "unmargined maturity factor used calendar years. §217.132(c)(9)(ii)(A)(1) (corrected formula, 85 FR 57961) measures S and E in "
        "business days over 250 with a floor of 0.04, and (c)(9)(iv)(B) measures M in business days. Business days now count Monday to "
        "Friday less Federal Reserve Banks holidays (1_Calibration F:G); parameters in B17:B19. Columns R, S and T are unchanged "
        f"because they feed remaining maturity, IR buckets, option delta and CEM (M2, M4). SA-CCR EAD changes by {d_sa/1e6:+.2f}m "
        f"across {len(sa_moved)} netting sets; CEM EAD unchanged.",
        "Medium", "Model Owner", "Closed (business days and floor applied)", "None"]
for c, v in enumerate(vals):
    if c == 1: ex.getCellByPosition(c, r).Value = today
    else: ex.getCellByPosition(c, r).String = v
r = 9
for c in range(5):
    cc.getCellByPosition(c, r).CellStyle = cc.getCellByPosition(c, r - 1).CellStyle
    cc.getCellByPosition(c, r).NumberFormat = cc.getCellByPosition(c, r - 1).NumberFormat
cc.getCellByPosition(0, r).String = "1.5"
cc.getCellByPosition(1, r).Value = today
cc.getCellByPosition(2, r).String = "Model Owner"
cc.getCellByPosition(3, r).String = (
    "Audit finding M1: 1_Calibration B17:B19 (duration rate, floor, unmargined cap) and F4:G holiday list; 8_CalcEngine AN:AQ new, Y and AB "
    "re-pointed (floor 0.04, business days / 250); 12_Governance rows 39 to 49; exception EX-010. R, S, T unchanged.")
cc.getCellByPosition(4, r).String = "Pending"

# ---- 6. red-team: break an input, require the named checks to flip to REVIEW, restore
def cellv(sheet, a): return sheet.getCellRangeByName(a)
sub_p = cellv(sl, "P4")
tests = []
def run(name, setter, restorer, expect_idx):
    setter(); doc.calculateAll(); st = status(); restorer(); doc.calculateAll()
    flipped = [i for i, s in enumerate(st) if s == "REVIEW"]
    tests.append((name, flipped, all(i in flipped for i in expect_idx)))
    print("red-team", name, "-> REVIEW in check rows", [CHK[i] + 1 for i in flipped], "expected", [CHK[i] + 1 for i in expect_idx])

def setp(sheet, a, v):
    c = cellv(sheet, a); old = c.Value
    return (lambda: setattr(c, "Value", v)), (lambda: setattr(c, "Value", old))
s, rs = setp(cal, "B18", 0.0)
# the count check can only fire if a trade has duration below 0.04, so pair the zero floor with a trade maturing in 3 business days
ir_row = next(i for i in range(FIRST, LAST + 1) if ce.getCellRangeByName(f"C{i}").String == "InterestRate")
mat = cellv(sl, f"P{ir_row}"); mat_old = mat.Value; st_old = cellv(sl, f"O{ir_row}").Value
def s_short():
    cellv(sl, f"O{ir_row}").Value = serial(datetime.date(2026, 3, 31)) - 10
    mat.Value = serial(datetime.date(2026, 4, 3))
    cellv(cal, "B18").Value = 0.04          # floor kept, then break Y by reverting this row to calendar days
    y = ce.getCellRangeByName(f"Y{ir_row}"); s_short.old = y.getFormula()
    y.setFormula(f"=(EXP(-0.05*R{ir_row})-EXP(-0.05*S{ir_row}))/0.05")
def r_short():
    ce.getCellRangeByName(f"Y{ir_row}").setFormula(s_short.old); mat.Value = mat_old; cellv(sl, f"O{ir_row}").Value = st_old
run("floor parameter 0", s, rs, [1])
s, rs = setp(cal, "B17", 0.06); run("rate parameter 0.06", s, rs, [0, 6])
s, rs = setp(cal, "B8", 365); run("business days per year 365", s, rs, [2, 6, 7])
s, rs = setp(cal, "B19", 100); run("unmargined cap 100", s, rs, [3, 7])
s, rs = setp(cal, "B9", 5); run("maturity floor 5", s, rs, [4])
run("trade near maturity with Y reverted to calendar days", s_short, r_short, [5, 6])
# count check: floor in Y removed (Y uses max with 0) on the short trade
def s_nofloor():
    y = ce.getCellRangeByName(f"Y{ir_row}"); s_nofloor.old = y.getFormula()
    cellv(sl, f"O{ir_row}").Value = serial(datetime.date(2026, 3, 31)) - 10
    mat.Value = serial(datetime.date(2026, 4, 3))
    y.setFormula(f"=(EXP(-{RATE}*AN{ir_row}/{B8})-EXP(-{RATE}*AO{ir_row}/{B8}))/{RATE}")
def r_nofloor():
    ce.getCellRangeByName(f"Y{ir_row}").setFormula(s_nofloor.old); mat.Value = mat_old; cellv(sl, f"O{ir_row}").Value = st_old
run("floor dropped from Y on a trade 3 business days from maturity", s_nofloor, r_nofloor, [5, 6])
# holiday removed (Memorial Day 2026) and holiday list truncated
hol_row = next(i for i, (d, n) in enumerate(HOL) if n == "Memorial Day" and d.year == 2026)
hc = cal.getCellByPosition(5, 4 + hol_row); hold = hc.Value
run("Memorial Day 2026 removed from the holiday list", lambda: setattr(hc, "Value", 0), lambda: setattr(hc, "Value", hold), [8])
last = cal.getCellByPosition(5, 4 + len(HOL) - 1); lastv = last.Value
last_rows = [cal.getCellByPosition(5, 4 + len(HOL) - 1 - k) for k in range(11)]; lastvs = [c.Value for c in last_rows]
def s_trunc():
    for c in last_rows: c.Value = 0
def r_trunc():
    for c, v in zip(last_rows, lastvs): c.Value = v
run("holiday list truncated before the latest maturity year", s_trunc, r_trunc, [10])
# one row's end business days replaced by calendar years x 250 (a calendar-day revert in AO)
ao = ce.getCellRangeByName(f"AO{ir_row + 3}"); ao_f = ao.getFormula()
run("one AO row replaced by calendar days", lambda: ao.setFormula(f"=$'2_Subledger'.P{ir_row+3}-{REP}"), lambda: ao.setFormula(ao_f), [9])
doc.calculateAll()
final_status = status()
print("restored:", final_status, "all red-team expected flips fired:", all(t[2] for t in tests))
print("AFTER charts", charts(), "errors", errors())
fin = snapshot()
print("final SA-CCR EAD", round(fin["sa_total"], 2), "delta", round(fin["sa_total"] - before["sa_total"], 2), "CEM", round(fin["cem_total"], 2))
for i in range(S.Count):
    sh = S.getByIndex(i)
    if sh.Name == "0_README":
        for rr in range(60):
            t = sh.getCellByPosition(0, rr).String
            if "1.4" in t or "v1." in t: print("README mentions version:", rr + 1, t[:140])
json.dump({"before": before, "after": fin, "pre": pre, "post": post, "hol": [[serial(d), n] for d, n in HOL], "moved": sa_moved},
          open(snapfile, "w"))
doc.storeToURL(uno.systemPathToFileUrl(dst), (pv("FilterName", "Calc MS Excel 2007 XML"),))
doc.close(True)
print("saved", dst)
