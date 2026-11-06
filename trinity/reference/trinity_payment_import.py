"""
Trinity Pharmacy - monthly payment import builder (replaces PaymentSales_Trinity.accdb / Form_DashBoard VBA).
Usage: python trinity_payment_import.py <ProviderPay.xlsx> <AR_Aging_Detail.xlsx> <MonLabel e.g. Sep> [outdir]
"""
import sys, os, pandas as pd, numpy as np
src, arf, mon = sys.argv[1], sys.argv[2], sys.argv[3]
out = sys.argv[4] if len(sys.argv) > 4 else '.'
EPOCH = pd.Timestamp('1899-12-30')
log = []
def L(step, id_, rx, inv, amt, action): log.append(dict(Step=step, ID=id_, Rx=rx, Invoice=inv, Amount=amt, Action=action))
# ---------- 1. Source remittance (Provider Pay) ----------
s = pd.read_excel(src)
need = ['Rx number','Dispense date','Patient name','Remit amt','Remit date','Check/ACH number','Check/ACH date']
miss = [c for c in need if c not in s.columns]
if miss: sys.exit(f'STOP: source missing columns {miss}')
s = s[s['Rx number'].notna()].copy()
s['Check/ACH number'] = s['Check/ACH number'].map(lambda x: None if pd.isna(x) else str(x))
s['Patient name'] = s['Patient name'].fillna('')
SRC_TOTAL = round(s['Remit amt'].sum(), 2)
keys = ['Rx number','Patient name','Dispense date','Remit date','Check/ACH number','Check/ACH date']
g = s.groupby(keys, dropna=False, sort=True)['Remit amt'].sum().reset_index()
g = g[g['Remit amt'].round(2) != 0].reset_index(drop=True)
g['ID'] = np.arange(1, len(g) + 1)
g = g.rename(columns={'Patient name': 'Payer name'})
g['Rx number'] = g['Rx number'].astype('int64').astype(str)
g['Invoice number'] = g['Rx number'] + (g['Dispense date'] - EPOCH).dt.days.astype(str)
pivot = g.groupby(['Remit date','Check/ACH number'], dropna=False)['Remit amt'].sum().round(2).reset_index()
# ---------- 2. Netting ----------
net_rx = g.groupby('Rx number')['Remit amt'].sum().round(2)
g = g[g['Rx number'].map(net_rx) != 0].copy()
net_inv = g.groupby('Invoice number')['Remit amt'].sum().round(2)
g['Net'] = g['Invoice number'].map(net_inv)
g = g[g['Net'] != 0]
gk = ['Rx number','Payer name','Dispense date','Remit date','Check/ACH number','Check/ACH date','Invoice number','Net']
t = g.groupby(gk, dropna=False).agg(ID=('ID','max')).reset_index().sort_values('ID')
t = t.rename(columns={'Net':'Remit amt'})
# FIX 1 (manual step in legacy): one row per Invoice number - keep latest remit date
d = t[t.duplicated('Invoice number', keep=False)]
for inv, grp in d.groupby('Invoice number'):
    keep = grp.sort_values(['Remit date','ID']).iloc[-1]
    for _, r in grp[grp.ID != keep.ID].iterrows():
        L('Dedupe', r.ID, r['Rx number'], inv, r['Remit amt'], f'Dropped duplicate of ID {keep.ID} (legacy Report3 double-count)')
    t = t[~t.ID.isin(grp[grp.ID != keep.ID].ID)]
t = t.reset_index(drop=True)
t['Invoice numberN'] = t['Invoice number'] + '_1'
t['sln'] = t.groupby(['Rx number','Remit amt']).cumcount() + 1
lw = t.groupby(['Rx number','sln'])['Remit amt'].sum().round(2)
ok = lw[lw != 0].index
t = t[pd.MultiIndex.from_frame(t[['Rx number','sln']]).isin(ok)].copy()
# ---------- 3. AR lookups ----------
ar = pd.read_excel(arf, dtype={'Num': str})
ar = ar[ar['Num'].notna() & (ar['Num'].str.strip() != '')].copy()
ar['invD6'] = ar['Num'].str[:6]
ar_last = ar.drop_duplicates('Num', keep='last').set_index('Num')
ar_first = ar.drop_duplicates('Num', keep='first').set_index('Num')
d6 = ar.drop_duplicates('invD6', keep='last').set_index('invD6')
t['Arbal'] = t['Invoice number'].map(ar_last['Open Balance'])
t['Arbal_1'] = t['Invoice numberN'].map(ar_last['Open Balance'])
t['Arbal_D6'] = t['Rx number'].map(d6['Open Balance']).fillna(0)
t['Arbal_invno_D6'] = t['Rx number'].map(d6['Num'])
# ---------- 4. Classification ----------
t['diff'] = (t['Arbal'] - t['Remit amt']).round(2)
t['diff_1'] = (t['Arbal_1'] - t['Remit amt']).round(2)
grEq0 = t[t['diff'] >= 0]
recGr0 = grEq0[grEq0['Remit amt'] > 0]
inv1 = t[(t['diff_1'] >= 0) & ~t.ID.isin(grEq0.ID) & (t['Remit amt'] > 0)]
rest = t[~t.ID.isin(set(recGr0.ID) | set(inv1.ID))].copy()
rest['DifferenceRest'] = (rest['Arbal_D6'] - rest['Remit amt'].abs()).round(2)
is29 = rest['DifferenceRest'].isin([-0.29, -0.34])
isadv = ((rest['DifferenceRest'] < 0) & ~is29) | ((rest['Remit amt'] < 0) & (rest['DifferenceRest'] > 0))
adv = rest[isadv].copy(); d29 = rest[is29 & ~isadv]; invrest = rest[~isadv & ~is29]
# FIX 2: net reversal/rebill pairs for the same Rx inside Advance
for rx, grp in adv.groupby('Rx number'):
    if len(grp) > 1 and (grp['Remit amt'] < 0).any() and (grp['Remit amt'] > 0).any():
        keep = grp.sort_values('Remit amt').iloc[0] # keep the reversal row, carry the net
        net = round(grp['Remit amt'].sum(), 2)
        adv.loc[adv.ID == keep.ID, 'Remit amt'] = net
        adv = adv[~adv.ID.isin(grp[grp.ID != keep.ID].ID)]
        L('Advance net', keep.ID, rx, keep['Invoice number'], net, f'Netted {len(grp)} reversal/rebill rows into one')
def rows(df, invcol):
    return pd.DataFrame({'ID': df.ID.values, 'Rx': df['Rx number'].values, 'Remit date': df['Remit date'].values,
        'Invoice number': df[invcol].values, 'Remit amt': df['Remit amt'].values})
imp = pd.concat([rows(recGr0,'Invoice number'), rows(inv1,'Invoice numberN'), rows(d29,'Invoice number')], ignore_index=True)
# FIX 3: Rest rows that reach the import -> apply to the Rx's open AR invoice(s), never above open balance
open_inv = ar[(ar['Transaction Type'] == 'Invoice') & (ar['Open Balance'] > 0)]
extra_adv = []; new_rows = []
for rx, grp in invrest.groupby('Rx number'):
    pool = pd.concat([grp[['ID','Remit date','Invoice number','Remit amt']],
        imp[imp.Rx == rx][['ID','Remit date','Invoice number','Remit amt']]])
    imp = imp[imp.Rx != rx]
    total = round(pool['Remit amt'].sum(), 2); rd = pool['Remit date'].max()
    cands = open_inv[open_inv.invD6 == rx]
    # prefer invoices already referenced by the pool, then the 6-digit match, then the rest oldest first
    pref = list(dict.fromkeys([i for i in pool['Invoice number'] if i in set(cands.Num)] +
        [i for i in grp['Arbal_invno_D6'].dropna() if i in set(cands.Num)] + list(cands.Num)))
    bal = {inv: float(ar_first.loc[inv, 'Open Balance']) for inv in pref}
    alloc = {}; left = 0.0
    for _, pr in pool.sort_values('ID').iterrows(): # each remit row funds invoices in order, keeps its own date
        amt_left = round(pr['Remit amt'], 2)
        if amt_left <= 0: # negative/zero remit never goes to the import
            extra_adv.append({'ID': pr['ID'], 'Rx number': rx, 'Invoice number': pr['Invoice number'],
                'Remit date': pr['Remit date'], 'Remit amt': amt_left, 'DifferenceRest': amt_left})
            L('STOP-review', pr['ID'], rx, pr['Invoice number'], amt_left, 'Non-positive remit moved to Advance'); continue
        for inv in pref:
            if amt_left <= 0: break
            take = round(min(bal[inv], amt_left), 2)
            if take <= 0: continue
            bal[inv] = round(bal[inv] - take, 2); amt_left = round(amt_left - take, 2)
            a = alloc.setdefault(inv, {'amt': 0.0, 'date': pr['Remit date']}); a['amt'] = round(a['amt'] + take, 2)
        left = round(left + amt_left, 2)
    for inv, a in alloc.items():
        new_rows.append(dict(ID=grp.ID.iloc[0], Rx=rx, **{'Remit date': a['date'], 'Invoice number': inv, 'Remit amt': a['amt']}))
    L('Re-point', ','.join(map(str, pool.ID)), rx, ' / '.join(pref[:3]), total,
        f'Rest row(s) applied to open invoice(s); unapplied {left}')
    if left > 0:
        r0 = grp.iloc[0]
        extra_adv.append(dict(ID=r0.ID, **{'Rx number': rx, 'Invoice number': r0['Invoice number'], 'Remit date': rd, 'Remit amt': left,
            'DifferenceRest': -left}))
imp = pd.concat([imp, pd.DataFrame(new_rows)], ignore_index=True)
if extra_adv: adv = pd.concat([adv, pd.DataFrame(extra_adv)], ignore_index=True)
# ---------- 5. Import sheet ----------
imp['Customer'] = imp['Invoice number'].map(ar_first['Customer'])
imp['Ref No'] = imp['Invoice number'] + '_P'
imp = imp.sort_values('ID', kind='stable')
final = pd.DataFrame({'Ref No': imp['Ref No'], 'Remit date': imp['Remit date'], 'Customer': imp['Customer'],
    'Payment method': 'Check', 'Deposit to account name': 'Undeposited Funds',
    'Invoice number': imp['Invoice number'], 'Remit amt': imp['Remit amt'].round(2), 'Reference No': imp['Ref No']})
nocust = final[final.Customer.isna()]
for _, r in nocust.iterrows(): L('No customer', '', '', r['Invoice number'], r['Remit amt'], 'Invoice not in AR - fix before import')
imp_total = round(final['Remit amt'].sum(), 2); adv_total = round(adv['Remit amt'].sum(), 2)
tie = pd.DataFrame([['Source remittance total', SRC_TOTAL], ['Import total', imp_total], ['Advance total', adv_total],
    ['Import + Advance', round(imp_total + adv_total, 2)], ['Difference (source - import - advance)', round(SRC_TOTAL - imp_total - adv_total, 2)]],
    columns=['Check', 'Amount'])
os.makedirs(out, exist_ok=True)
wp = os.path.join(out, f'Working_Trinity_{mon}.xlsx'); ip = os.path.join(out, f'Import_Trinity_{mon}.xlsx')
with pd.ExcelWriter(wp) as xw:
    recGr0.to_excel(xw, sheet_name='RecordGr0', index=False); inv1.to_excel(xw, sheet_name='RecordGr0_1', index=False)
    rest.to_excel(xw, sheet_name='Record Rest', index=False); ar.to_excel(xw, sheet_name='ArReport', index=False)
    pivot.to_excel(xw, sheet_name='Pivot', index=False); adv.to_excel(xw, sheet_name='Advance', index=False)
    d29.to_excel(xw, sheet_name='Diff29', index=False); final.to_excel(xw, sheet_name='ImportSheet', index=False)
    tie.to_excel(xw, sheet_name='TieOut', index=False); pd.DataFrame(log).to_excel(xw, sheet_name='Review_Log', index=False)
with pd.ExcelWriter(ip) as xw: final.to_excel(xw, sheet_name='Sheet1', index=False)
print(tie.to_string(index=False)); print('import rows', len(final), '| advance rows', len(adv), '| log entries', len(log))
