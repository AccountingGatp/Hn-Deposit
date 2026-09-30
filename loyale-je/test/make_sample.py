"""Builds a synthetic 'Loyale Deposit Output' workbook for testing (not real client data)."""
import sys, openpyxl, datetime as dt
H = ['Date','Book Name','Reference Number','Deposit Amount','Hn - Undeposited','Hn - Copay',
     'Sagebrush - Undeposited','Sagebrush - Copay','Hyson - Undeposited','Hyson - Copay',
     'SC old - Undeposited','SC old - Copay','Difference','Books','Bank','JN']
def row(d, ref, dep, hn=None, diff=None, **oth):
    r = dict(zip(H, [None]*len(H)))
    r.update({'Date': dt.datetime(2026,9,d), 'Book Name':'HN', 'Reference Number': ref, 'Deposit Amount': dep,
              'Hn - Undeposited': hn, 'Difference': diff, 'Books': dep, 'Bank': dep, 'JN': ref})
    for k, v in oth.items(): r[k.replace('_',' - ').replace('SC old','SC old')] = v
    return [r[h] for h in H]
rows = [
    row(1, 900101, 1250.00, 1250.00),
    row(1, 900102, 480.35, 430.35, 50.00),            # split
    row(2, 900103, 75.10, None, 75.10),               # 11007 only
    None,                                             # blank row
    row(3, 900104, 0.3, 0.1+0.2),                      # float artifact
    row(4, 900105, 2000.00, 1500.00, 500.00),   # split
    row(5, 900106, 610.00, 500.00, **{'Sagebrush_Undeposited': 110.00}),   # manual review
    row(8, 900107, 1999.99, 1000.00, 999.99),         # split
    None,
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Summary'
ws.append(['Loyale Deposit Summary']); ws.append([])
ws.append(['Deposit Amount', 6415.74]); ws.append(['Hn - Undeposited', 4680.65]); ws.append(['Difference', 1125.09])  # deliberately wrong (true 1625.09) to exercise the Summary check
df = wb.create_sheet('Dataformat'); df.append(H)
for r in rows: df.append(r if r else [None]*len(H))
for c in df['A'][1:]: c.number_format = 'mm/dd/yyyy'
wb.save(sys.argv[1])
