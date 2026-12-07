"""Data release D1: add an Exercise Date to every option on 2_Subledger (workbook v1.6), via LibreOffice.
Usage: python3 apply_d1.py <in.xlsx> <out.xlsx> <snapshots.json>

Why: 12 CFR 217.132(c)(9)(iii)(B)(2)(iv) measures T for the supervisory delta to the latest contractual
exercise date. The sub-ledger had no exercise date, and the original generator scripts no longer exist,
so this script adds the field directly. Every existing column is left untouched; two columns are appended:
  AB "Exercise Date", AC "Exercise Date basis" (options only; non-options stay blank).

Rules (decided by Felix, 7 Dec 2026):
  1. FX, equity and commodity options: Exercise Date = Maturity Date (for these the option expiry is the maturity).
  2. Swaptions with a Start Date after the report date and on or before maturity (forward start):
     Exercise Date = Start Date (the underlying swap starts on exercise).
  3. All other swaptions (Start Date = report date, or Start Date after maturity, see H1):
     a market-style expiry from the grid 3m, 6m, 1y, 2y, 5y, 10y, choosing only expiries that leave at least
     1 year of the underlying swap after exercise. The pick is derived from the trade's own Trade ID
     (SHA-256 of the ID, modulo the number of qualifying expiries), so it is reproducible and does not change
     if trades are added, removed or re-sorted; the drawn date is rolled to
     the next business day (Federal Reserve Banks holidays, as in 1_Calibration F:G).
     If no grid expiry leaves 1 year (maturity within 1y 3m of the report date), Exercise Date = Maturity Date
     and the basis says so.
Nothing reads AB:AC in this version, so no exposure amount may move (verified below).
"""
import sys, json, datetime, hashlib
import uno
from com.sun.star.beans import PropertyValue

src, dst, snapfile = sys.argv[1], sys.argv[2], sys.argv[3]
PICK_RULE = "SHA-256(Trade ID) mod n"


def pick(trade_id, options):
    h = int(hashlib.sha256(str(trade_id).encode("utf-8")).hexdigest(), 16)
    return options[h % len(options)]


GRID = [(3, "3m"), (6, "6m"), (12, "1y"), (24, "2y"), (60, "5y"), (120, "10y")]
MIN_TAIL_MONTHS = 12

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
todate = lambda v: EPOCH + datetime.timedelta(days=int(v))
today = serial(datetime.date(2026, 12, 7))
FIRST, LAST = 4, 5203
sl = S.getByName("2_Subledger"); cal = S.getByName("1_Calibration")
gov = S.getByName("12_Governance"); cmp_ = S.getByName("11_Comparison")
REPD = todate(cal.getCellRangeByName("B5").Value)
assert REPD == datetime.date(2026, 3, 31), REPD
assert sl.getCellRangeByName("AA3").String == "NICA (USD)" and not sl.getCellRangeByName("AB3").String, "2_Subledger layout changed"
HOL = {todate(v[0]) for v in cal.getCellRangeByName("F5:F400").getDataArray() if v[0]}


def add_months(d, m):
    y, mo = divmod(d.month - 1 + m, 12)
    y += d.year; mo += 1
    last = (datetime.date(y + (mo == 12), mo % 12 + 1, 1) - datetime.timedelta(days=1)).day
    return datetime.date(y, mo, min(d.day, last))


def next_bd(d):
    while d.weekday() >= 5 or d in HOL:
        d += datetime.timedelta(days=1)
    return d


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

# ---- 1. derive exercise dates
data = sl.getCellRangeByName(f"A{FIRST}:AA{LAST}").getDataArray()
ex_dates, basis = [], []
for row in data:
    tid, ac, is_opt, start, mat = row[0], row[4], row[16], row[14], row[15]
    if is_opt != 1:
        ex_dates.append(None); basis.append(""); continue
    st, mt = todate(start), todate(mat)
    if ac != "InterestRate":
        ex_dates.append(mt); basis.append("MATURITY: FX, equity or commodity option, expiry = maturity")
    elif REPD < st <= mt:
        ex_dates.append(st); basis.append("START DATE: forward-start swaption, exercise = underlying swap start")
    else:
        ok = []
        for m, lab in GRID:
            e = next_bd(add_months(REPD, m))
            if add_months(e, MIN_TAIL_MONTHS) <= mt:
                ok.append((e, lab))
        if ok:
            e, lab = pick(tid, ok)
            why = "start after maturity (H1)" if st > mt else "spot start"
            ex_dates.append(e); basis.append(f"TENOR DRAW {lab}: {why} swaption, pick from SHA-256 of Trade ID, at least 1y of swap left")
        else:
            ex_dates.append(mt); basis.append("MATURITY: spot swaption within 1y 3m of maturity, no grid expiry leaves 1y of swap")

# ---- 2. write AB:AC
for k, (h, src_col) in enumerate((("Exercise Date", 15), ("Exercise Date basis", 10))):
    c = sl.getCellByPosition(27 + k, 2)
    c.CellStyle = sl.getCellByPosition(26, 2).CellStyle; c.String = h
    sl.Columns.getByIndex(27 + k).Width = sl.Columns.getByIndex(src_col).Width * (1 if k == 0 else 4)
for i, (e, b) in enumerate(zip(ex_dates, basis)):
    r = FIRST - 1 + i
    a = sl.getCellByPosition(27, r); t = sl.getCellByPosition(28, r)
    a.CellStyle = sl.getCellByPosition(15, r).CellStyle; a.NumberFormat = sl.getCellByPosition(15, r).NumberFormat
    t.CellStyle = sl.getCellByPosition(10, r).CellStyle
    if e is not None:
        a.Value = serial(e); t.String = b
note = sl.getCellRangeByName("A2")
note.String = note.String + " v1.6 data release: Exercise Date (AB) and its basis (AC) added for the 686 options; see EX-011."

# ---- 3. 12_Governance checks with independent control values (rows 50 to 54)
n_opt = sum(1 for e in ex_dates if e is not None)
ctrl_sum = sum(serial(e) for e in ex_dates if e is not None)
ctrl_draw = sum(1 for b in basis if b.startswith("TENOR DRAW"))
gov.Rows.insertByIndex(49, 5)
for r in range(49, 54):
    for c in range(4):
        gov.getCellByPosition(c, r).CellStyle = gov.getCellByPosition(c, 26).CellStyle
SL = "$'2_Subledger'"
col = lambda L: f"{SL}.${L}$4:${L}$5203"
REP = "$'1_Calibration'.$B$5"
rows = [
    ("Options with a blank Exercise Date on 2_Subledger (count)", 0,
     f"=COUNTIFS({col('Q')};1;{col('AB')};\"\")", "z"),
    ("Non-options carrying an Exercise Date (count)", 0,
     f"=COUNTIFS({col('Q')};0;{col('AB')};\"<>\")", "z"),
    ("Options with Exercise Date on or before the report date or after the Maturity Date (count)", 0,
     f"=SUMPRODUCT(({col('Q')}=1)*(({col('AB')}<={REP})+({col('AB')}>{col('P')})>0))", "z"),
    (f"Sum of option Exercise Date serials, control total from the data release script ({n_opt} options)", ctrl_sum,
     f"=SUMPRODUCT(({col('Q')}=1)*{col('AB')})", "eq"),
    ("Swaptions with a tenor-draw exercise date picked from the Trade ID (count; control from the data release script)", ctrl_draw,
     f"=COUNTIFS({col('Q')};1;{col('AC')};\"TENOR DRAW*\")", "eq"),
]
for i, (lab, exp, act, kind) in enumerate(rows):
    r = 49 + i; rr = r + 1
    gov.getCellByPosition(0, r).String = lab
    gov.getCellByPosition(1, r).Value = exp
    gov.getCellByPosition(2, r).setFormula(act)
    gov.getCellByPosition(3, r).setFormula({"eq": f"=IF(ABS(C{rr}-B{rr})<0.5;\"PASS\";\"REVIEW\")",
                                            "z": f"=IF(C{rr}=B{rr};\"PASS\";\"REVIEW\")"}[kind])
CHK = list(range(49, 54))
status = lambda: [gov.getCellByPosition(3, r).String for r in CHK]
after = snapshot()
print("checks after build:", status(), [gov.getCellByPosition(2, r).Value for r in CHK])
sa_moved = [k for k in after["sa"] if abs(after["sa"][k] - before["sa"][k]) > 0.005]
cem_moved = [k for k in after["cem"] if abs(after["cem"][k] - before["cem"][k]) > 0.005]
print("AFTER SA-CCR EAD", round(after["sa_total"], 2), "delta", after["sa_total"] - before["sa_total"],
      "sets moved", len(sa_moved), "| CEM", round(after["cem_total"], 2), "delta", after["cem_total"] - before["cem_total"], "sets moved", len(cem_moved))

# ---- 4. exception log and change control
ex = S.getByName("13_ExceptionLog"); cc = S.getByName("14_ChangeControl")
assert ex.getCellByPosition(0, 13).String == "EX-010" and not ex.getCellByPosition(0, 14).String, "EX log layout changed"
assert cc.getCellByPosition(0, 9).String == "1.5" and not cc.getCellByPosition(0, 10).String, "change control layout changed"
from collections import Counter
cnt = Counter(b.split(":")[0] for b in basis if b)
n_mat_short = sum(1 for b in basis if b.startswith("MATURITY: spot"))
r = 14
for c in range(8):
    ex.getCellByPosition(c, r).CellStyle = ex.getCellByPosition(c, r - 1).CellStyle
    ex.getCellByPosition(c, r).NumberFormat = ex.getCellByPosition(c, r - 1).NumberFormat
vals = ["EX-011", None, "2_Subledger AB:AC; 12_Governance rows 50 to 54",
        "Data release D1 (prerequisite for audit finding M2). §217.132(c)(9)(iii)(B)(2)(iv) measures T to the latest contractual "
        "exercise date, which the sub-ledger did not hold and the original generator could not reproduce. Exercise Date added for "
        f"all {n_opt} options; existing columns unchanged. FX, equity and commodity options: Maturity Date "
        f"({cnt['MATURITY'] - n_mat_short}). Forward-start swaptions: Start Date ({cnt['START DATE']}). Other swaptions: market-style "
        f"expiry (grid 3m to 10y, at least 1y of swap left) picked from a SHA-256 hash of the Trade ID, so the pick is reproducible and unaffected by adding or re-sorting trades ({ctrl_draw}); {n_mat_short} spot swaptions "
        "within 1y 3m of maturity keep Maturity Date. These are synthetic assumptions, not booked terms. No exposure amount moves "
        "in this release; M2 will read AB.",
        "Medium", "Model Owner", "Open (assumption applied)", "Replace with booked exercise dates if a trade-level source is added"]
for c, v in enumerate(vals):
    if c == 1: ex.getCellByPosition(c, r).Value = today
    else: ex.getCellByPosition(c, r).String = v
r = 10
for c in range(5):
    cc.getCellByPosition(c, r).CellStyle = cc.getCellByPosition(c, r - 1).CellStyle
    cc.getCellByPosition(c, r).NumberFormat = cc.getCellByPosition(c, r - 1).NumberFormat
cc.getCellByPosition(0, r).String = "1.6"
cc.getCellByPosition(1, r).Value = today
cc.getCellByPosition(2, r).String = "Model Owner"
cc.getCellByPosition(3, r).String = ("Data release D1: 2_Subledger AB (Exercise Date) and AC (basis) added for the 686 options, existing columns "
                                     "unchanged; 12_Governance rows 50 to 54; exception EX-011. No exposure amount changes. Prerequisite for M2.")
cc.getCellByPosition(4, r).String = "Pending"

# ---- 5. red-team
tests = []
def run(name, setter, restorer, expect_idx):
    setter(); doc.calculateAll(); st = status(); restorer(); doc.calculateAll()
    flipped = [i for i, s in enumerate(st) if s == "REVIEW"]
    tests.append(all(i in flipped for i in expect_idx))
    print("red-team", name, "-> REVIEW in rows", [CHK[i] + 1 for i in flipped], "expected", [CHK[i] + 1 for i in expect_idx])

opt_i = next(i for i, e in enumerate(ex_dates) if e is not None)
non_i = next(i for i, e in enumerate(ex_dates) if e is None)
oc = sl.getCellByPosition(27, FIRST - 1 + opt_i); ov = oc.Value
nc = sl.getCellByPosition(27, FIRST - 1 + non_i)
mat_v = sl.getCellByPosition(15, FIRST - 1 + opt_i).Value
run("option exercise date blanked", lambda: oc.setFormula(""), lambda: setattr(oc, "Value", ov), [0, 2, 3])
run("option exercise date moved past maturity", lambda: setattr(oc, "Value", mat_v + 30), lambda: setattr(oc, "Value", ov), [2, 3])
run("exercise date put on a non-option", lambda: setattr(nc, "Value", ov), lambda: nc.setFormula(""), [1])
run("option exercise date shifted by one day", lambda: setattr(oc, "Value", ov - 1), lambda: setattr(oc, "Value", ov), [3])
bc = next(sl.getCellByPosition(28, FIRST - 1 + i) for i, b in enumerate(basis) if b.startswith("TENOR"))
bv = bc.String
run("tenor-draw basis relabelled", lambda: bc.setString("MATURITY: edited"), lambda: bc.setString(bv), [4])
doc.calculateAll()
print("restored:", status(), "all red-team expected flips fired:", all(tests))
fin = snapshot()
print("AFTER charts", charts(), "errors", errors(), "final SA-CCR delta", fin["sa_total"] - before["sa_total"], "CEM delta", fin["cem_total"] - before["cem_total"])
print("basis counts", dict(cnt), "tenor draws by label", dict(Counter(b.split(":")[0] for b in basis if b.startswith("TENOR"))))
json.dump({"before": before, "after": fin, "pick_rule": PICK_RULE, "ctrl_sum": ctrl_sum, "ctrl_draw": ctrl_draw,
           "redteam_ok": all(tests), "status": status()}, open(snapfile, "w"))
doc.storeToURL(uno.systemPathToFileUrl(dst), (pv("FilterName", "Calc MS Excel 2007 XML"),))
doc.close(True)
print("saved", dst)
