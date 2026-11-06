"""Generate a synthetic Provider Pay + A/R Aging Detail pair that exercises every SOP branch.
Usage: python make_fixture.py <outdir> [seed]"""
import sys, os, random, datetime as dt
from openpyxl import Workbook
out = sys.argv[1]; seed = int(sys.argv[2]) if len(sys.argv) > 2 else 1
random.seed(seed); os.makedirs(out, exist_ok=True)
EPOCH = dt.date(1899, 12, 30)
ser = lambda d: (d - EPOCH).days
custs = ['ANTHEM BCBS', 'Prescription Sol PDP', 'CVS Caremark', 'Express Scripts', 'OptumRx', 'Humana']
remit_days = [dt.date(2026, 9, d) for d in (2, 4, 9, 11, 16, 18, 23, 25, 30)]
checks = {d: random.choice([f'EFT-{random.randint(10**7, 10**8-1)}', random.randint(10**13, 10**14-1)]) for d in remit_days}
src, ar = [], []
def S(rx, disp, amt, rd=None, name=None):
    rd = rd or random.choice(remit_days)
    src.append([rx, disp, name or f'PATIENT {rx % 97}', round(amt, 2), rd, checks[rd], rd])
def A(num, disp, amt, open_, cust=None, typ='Invoice'):
    ar.append([disp, typ, num, cust or random.choice(custs), 'Trinity', disp + dt.timedelta(30), amt, open_])
rx = 400000
def nrx():
    global rx; rx += random.randint(1, 37); return rx
def dday(): return dt.date(2026, 8, 1) + dt.timedelta(random.randint(0, 40))
# bulk normal: paid fully / partially
for _ in range(400):
    r, d = nrx(), dday(); amt = round(random.uniform(1, 400), 2)
    A(f'{r}{ser(d)}', d, amt, amt if random.random() < .8 else round(amt + random.uniform(0, 50), 2))
    if random.random() < .2:  # claim + reversal + re-claim lines within the remit
        rd = random.choice(remit_days); S(r, d, amt, rd); S(r, d, -amt, rd); S(r, d, amt, rd)
    else: S(r, d, amt)
# older AR noise, payments, journal entries
for _ in range(300):
    r, d = nrx(), dday() - dt.timedelta(200); amt = round(random.uniform(1, 300), 2)
    A(f'{r}{ser(d)}', d, amt, random.choice([0, amt]))
for _ in range(15): A(f'PMT{random.randint(1000,9999)}', dday(), -50, -round(random.uniform(1, 50), 2), typ='Payment')
for _ in range(5): A(f'JE{random.randint(100,999)}', dday(), -20, -round(random.uniform(1, 20), 2), typ='Journal Entry')
ar.append([None]*8)  # blank row mid-file
# _1 invoices: base closed, _1 open
for _ in range(4):
    r, d = nrx(), dday(); amt = round(random.uniform(5, 90), 2)
    A(f'{r}{ser(d)}', d, amt, 0); A(f'{r}{ser(d)}_1', d, amt, amt); S(r, d, amt)
# fully reversed Rx (net zero)
for _ in range(6):
    r, d = nrx(), dday(); amt = round(random.uniform(5, 90), 2); A(f'{r}{ser(d)}', d, amt, amt)
    S(r, d, amt, remit_days[1]); S(r, d, -amt, remit_days[5])
# same invoice paid on two remit dates (dedupe)
for _ in range(5):
    r, d = nrx(), dday(); amt = round(random.uniform(20, 90), 2); A(f'{r}{ser(d)}', d, amt * 2, amt * 2)
    S(r, d, amt, remit_days[0]); S(r, d, amt, remit_days[6])
# +X / -X under different dispense dates (sln pair-off)
for _ in range(3):
    r, d = nrx(), dday(); d2 = d + dt.timedelta(3); amt = round(random.uniform(5, 50), 2)
    A(f'{r}{ser(d)}', d, amt, amt); A(f'{r}{ser(d2)}', d2, 10, 10)
    S(r, d, amt); S(r, d2, -amt); S(r, d2, 10, remit_days[7])
# 9-digit Rx (advance)
for _ in range(3): S(193507000 + random.randint(1, 999), dt.date(2025, 12, 31), round(random.uniform(1, 30), 2))
# recoupment: negative remit, no AR
for _ in range(3): r, d = nrx(), dday(); S(r, d, -round(random.uniform(5, 60), 2))
# reversal/rebill pair, both advance (not in AR) -> H2 net
for _ in range(2):
    r, d = nrx(), dday(); a = round(random.uniform(20, 60), 2)
    S(r, d, -a); S(r, d + dt.timedelta(2), round(a + random.choice([.08, -.08]), 2))
# Inv_Rest re-point: own invoice closed, other invoice for same Rx open
for k in range(4):
    r, d = nrx(), dday(); amt = round(random.uniform(20, 60), 2); d0 = d - dt.timedelta(20)
    A(f'{r}{ser(d)}', d, amt, 0)                          # own invoice closed
    o1 = round(amt * .6, 2); A(f'{r}{ser(d0)}', d0, o1, o1)  # older open
    o2 = round(amt * .4 - (0.52 if k == 0 else -5), 2)       # k==0 leaves a leftover
    A(f'{r}{ser(d0 + dt.timedelta(1))}', d0 + dt.timedelta(1), 99, o2)
    A(f'{r}{ser(d)}', d, 0, 0, typ='Payment')               # last D6 row → Arbal_D6 = 0? keep big
    ar.pop(); A(f'{r}{ser(d) + 400}', d, amt + 10, amt + 10, typ='Invoice')  # latest D6 row, open >= amt
    S(r, d, amt)
# H3 leftover: a RecordGr0 sibling joins the pool; its invoice's FIRST AR row is lower than its last
r, d = nrx(), dday(); amt = 32.30; d3 = d - dt.timedelta(5)
A(f'{r}{ser(d)}', d, amt, 0); A(f'{r}{ser(d3)}', d3, 15, 14.48); A(f'{r}{ser(d3)}', d3, 15, 15.00)
A(f'{r}{ser(d) + 400}', d, amt, amt); S(r, d, amt); S(r, d3, 15.00)
# H3 non-positive: negative remit whose Rx D6 balance equals |amt| -> Inv_Rest -> STOP-review
r, d = nrx(), dday(); A(f'{r}{ser(d)}', d, 18.25, 18.25); S(r, d - dt.timedelta(9), -18.25); S(r, d, 18.25 + 7, remit_days[3])
# Diff29: Arbal_D6 - amt == -0.29
for _ in range(2):
    r, d = nrx(), dday(); amt = round(random.uniform(10, 40), 2)
    A(f'{r}{ser(d)}', d, amt, round(amt - 0.29, 2)); S(r, d, amt)
# duplicate AR Num with different customers
r, d = nrx(), dday(); A(f'{r}{ser(d)}', d, 42.5, 42.5, 'ANTHEM BCBS'); A(f'{r}{ser(d)}', d, 42.5, 42.5, 'CVS Caremark'); S(r, d, 42.5)
random.shuffle(src)
wb = Workbook(); ws = wb.active
ws.append(['Location', 'Rx number', 'Dispense date', 'Patient name', 'Remit number', 'Remit amt', 'Remit date', 'Remit type', 'Check/ACH number', 'Check/ACH date', 'Match to claim'])
for s in src: ws.append(['Trinity', s[0], s[1], s[2], 'R1', s[3], s[4], 'EFT', s[5], s[6], 'Y'])
ws.append([None] * 11)
wb.save(os.path.join(out, 'Sep_Provider_Pay.xlsx'))
wb = Workbook(); ws = wb.active
ws.append(['Date', 'Transaction Type', 'Num', 'Customer', 'Location', 'Due Date', 'Amount', 'Open Balance'])
for a in ar:
    num = a[2]
    if isinstance(num, str) and num.isdigit() and random.random() < .5: num = int(num)  # mix numeric / text cells
    ws.append([a[0], a[1], num, a[3], a[4], a[5], a[6], a[7]])
for _ in range(3): ws.append([None] * 8)
wb.save(os.path.join(out, 'Trinity_Pharmacy_LLC_A_R_Aging_Detail_Report.xlsx'))
print('src rows', len(src), 'ar rows', len(ar))
