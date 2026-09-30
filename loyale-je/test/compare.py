"""Compare app output with the SOP reference-script output, then recalc via LibreOffice and check PASS."""
import sys, openpyxl, subprocess, os, tempfile, shutil
app, ref = sys.argv[1], sys.argv[2]
A, R = openpyxl.load_workbook(app), openpyxl.load_workbook(ref)
print('app tabs', A.sheetnames); print('ref tabs', R.sheetnames)
assert A.sheetnames == R.sheetnames, 'tab order differs'
bad = 0
for name in ['11007', '11001', 'Sheet1', 'Source']:
    a, r = A[name], R[name]
    for row_r, row_a in zip(r.iter_rows(), a.iter_rows()):
        for cr, ca in zip(row_r, row_a):
            if cr.value != ca.value or (cr.value is not None and cr.number_format != ca.number_format):
                bad += 1; print('DIFF', name, cr.coordinate, repr(cr.value), repr(ca.value), cr.number_format, ca.number_format)
    assert a.max_row == r.max_row, (name, a.max_row, r.max_row)
    for k in 'ABCDEF':
        wr, wa = r.column_dimensions[k].width, a.column_dimensions[k].width
        if name in ('11007', '11001') and abs((wr or 0) - (wa or 0)) > 0.01: bad += 1; print('WIDTH', name, k, wr, wa)
a, r = A['JE Check'], R['JE Check']
for i in range(1, 11):
    for c in 'ABCD':
        vr, va = r[f'{c}{i}'].value, a[f'{c}{i}'].value
        if vr != va and not (isinstance(vr, str) and isinstance(va, str) and vr.lstrip('=') == va.lstrip('=')):
            bad += 1; print('JE DIFF', f'{c}{i}', repr(vr), repr(va))
print('Manual Review app extra col:', A['Manual Review'][1][-1].value if 'Manual Review' in A.sheetnames else None)
print('cell differences:', bad)
# recalc with LibreOffice
d = tempfile.mkdtemp()
subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', d, app], capture_output=True, timeout=120)
C = openpyxl.load_workbook(os.path.join(d, os.path.basename(app)), data_only=True)['JE Check']
st = [(C[f'A{i}'].value, C[f'B{i}'].value, C[f'C{i}'].value, C[f'D{i}'].value) for i in range(4, 14)]
for s in st: print('  ', s)
print('ALL PASS after LibreOffice recalc' if all(s[3] == 'PASS' for s in st) else 'SOME CHECK FAILED')
shutil.rmtree(d)
