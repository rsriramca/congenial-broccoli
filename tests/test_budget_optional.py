"""Budget-optional behaviour. Run: python tests/test_budget_optional.py  (or python -m pytest tests)

Mode P (budget present) is covered by test_dashboard.py / test_reconciliation.py and by the byte-identical rebuild test.
Here: Mode A (Sales_Budget sheet absent = actuals-only), and M-tests (sheet present but empty / malformed must be REJECTED, never silently treated as absent).
Variants are written to a temp dir; the committed source file is never modified.
"""
import hashlib, json, os, subprocess, sys, tempfile
import pandas as pd
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__))); sys.path.insert(0, ROOT)
import run_mis
from mis_engine import SCOPE_DISCLOSURE
SRC = os.path.join(ROOT, 'data', 'source', 'Nova_CFO_MIS_Complete_Synthetic_Dataset.xlsx')
DASH = os.path.join(ROOT, 'src', 'build_dashboard.py')
TMP = tempfile.mkdtemp(prefix='budget_optional_')
sha = lambda p: hashlib.sha256(open(p, 'rb').read()).hexdigest()

def variant(name, mut):
    p = os.path.join(TMP, name + '.xlsx'); run_mis._write_variant(SRC, p, mut); return p
def dash(inp, out):
    return subprocess.run([sys.executable, '-I', DASH, '--input', inp, '--out', out], capture_output=True, text=True)
def _set(x, df): x['Sales_Budget'] = df
def _nonnum(x):
    b = x['Sales_Budget'].copy(); b['Revenue_Budget_INR'] = b['Revenue_Budget_INR'].astype(object); b.loc[3, 'Revenue_Budget_INR'] = 'n/a'; x['Sales_Budget'] = b
def _badmonth(x):
    b = x['Sales_Budget'].copy(); b.loc[5, 'Month'] = '2031-01'; x['Sales_Budget'] = b
def _inf(col, val):
    def f(x):
        b = x['Sales_Budget'].copy(); b[col] = b[col].astype(float); b.loc[3, col] = val; x['Sales_Budget'] = b
    return f
ABSENT = variant('absent', lambda x: x.pop('Sales_Budget'))
BAD = {'empty': lambda x: _set(x, x['Sales_Budget'].iloc[0:0]), 'missing_column': lambda x: _set(x, x['Sales_Budget'].drop(columns=['COGS_Budget_INR'])),
       'non_numeric': _nonnum,
       **{f'{s}_inf_{c[:3]}': _inf(c, v) for s, v in (('pos', float('inf')), ('neg', float('-inf'))) for c in ('Revenue_Budget_INR', 'COGS_Budget_INR', 'Gross_Profit_Budget_INR')},
       'bad_month': _badmonth, 'duplicate_key': lambda x: _set(x, pd.concat([x['Sales_Budget'], x['Sales_Budget'].iloc[[3]]], ignore_index=True))}

def test_absent_dashboard_builds_with_scope_sentence_and_no_budget_content():
    out = os.path.join(TMP, 'dash_absent'); r = dash(ABSENT, out); assert r.returncode == 0, r.stderr
    h = open(os.path.join(out, 'Nova_FPA_Dashboard.html'), encoding='utf-8').read(); d = json.load(open(os.path.join(out, 'dashboard_data.json')))
    assert SCOPE_DISCLOSURE in h and h.lower().count('budget') == 1, 'scope sentence only'
    assert 'budget' not in d and 'Budget comparability' not in h and 'DATA-QUALITY WARNING' not in h and 'region and product effects overlap' in h
    assert 'Not validated in Excel Desktop' in h and 'no live refresh' in h

def test_absent_actuals_equal_present_actuals():
    out = os.path.join(TMP, 'dash_absent2'); dash(ABSENT, out); a = json.load(open(os.path.join(out, 'dashboard_data.json')))
    p = json.load(open(os.path.join(ROOT, 'outputs', 'v2', 'dashboard_data.json')))
    for k in ('monthly', 'total', 'regions', 'products', 'ytd_current', 'ytd_prior', 'ytd_change', 'overlap'): assert a[k] == p[k], k

def test_present_dashboard_unchanged_by_this_change():
    out = os.path.join(TMP, 'dash_present'); assert dash(SRC, out).returncode == 0
    for f in ('Nova_FPA_Dashboard.html', 'dashboard_data.json'): assert sha(os.path.join(out, f)) == sha(os.path.join(ROOT, 'outputs', 'v2', f)), f

def test_present_but_unusable_budget_is_rejected_by_dashboard_and_writes_nothing():
    for name, mut in BAD.items():
        out = os.path.join(TMP, 'dash_' + name); r = dash(variant(name, mut), out)
        assert r.returncode == 2 and 'ERROR' in r.stderr and not os.path.exists(out), (name, r.returncode, r.stderr[:200])

def test_present_but_unusable_budget_is_rejected_by_engine_load():
    import mis_engine
    for name in ('empty', 'missing_column', 'non_numeric', *[k for k in BAD if '_inf_' in k]):   # bad_month / duplicate_key stay workbook controls (BLOCKED) in the engine path
        try: mis_engine.load(variant(name + '_e', BAD[name]))
        except mis_engine.EngineError as e: assert 'Sales_Budget' in str(e), (name, str(e))
        else: raise AssertionError(f'{name}: engine accepted an unusable budget sheet')

def test_source_file_untouched():
    assert sha(SRC) == open(os.path.join(ROOT, 'data', 'source', 'SHA256SUMS')).read().split()[0]

def _workbook(inp, root):
    """Run the MIS on inp in a temp root and return the produced workbook path (candidate or blocked)."""
    import glob
    r = subprocess.run([sys.executable, '-I', os.path.join(ROOT, 'run_mis.py'), 'run', '--input', inp, '--root', root], capture_output=True, text=True)
    f = [g for g in glob.glob(os.path.join(root, 'runs', '*', '*', '*.xlsx')) if os.sep + 'input' + os.sep not in g]
    assert f, r.stdout + r.stderr
    return f[0]

# Data_Dictionary labels that stand for several sheets. Any OTHER label must be the exact name of a sheet in the workbook.
GROUPED_LABELS = {'Region / Product sheets': ('Region_Performance', 'Product_Performance')}
SELF_EXEMPT = {'Data_Dictionary'}      # the dictionary does not describe itself (documented exemption)

def _dict_gap(path):
    """Returns (sheets not documented, dictionary labels that refer to a sheet that does not exist in this workbook)."""
    import openpyxl
    wb = openpyxl.load_workbook(path); labels = {str(r[0]) for r in wb['Data_Dictionary'].iter_rows(min_row=5, values_only=True) if r[0]}
    sheets = set(wb.sheetnames); documented = set()
    phantom = []
    for lab in sorted(labels):
        if lab in GROUPED_LABELS:
            documented.update(GROUPED_LABELS[lab]); phantom += [f'{lab} -> {s}' for s in GROUPED_LABELS[lab] if s not in sheets]
        else:
            documented.add(lab)
            if lab not in sheets: phantom.append(lab)
    return sorted(sheets - documented - SELF_EXEMPT), phantom

def test_dictionary_check_detects_a_nonexistent_sheet_reference():
    import openpyxl, shutil
    src = _workbook(ABSENT, os.path.join(TMP, 'dd_neg')); bad = os.path.join(TMP, 'dd_neg_tampered.xlsx'); shutil.copy(src, bad)
    wb = openpyxl.load_workbook(bad); ws = wb['Data_Dictionary']; ws.cell(ws.max_row + 1, 1, 'Totally_Fake_Sheet'); wb.save(bad)
    assert _dict_gap(bad)[1] == ['Totally_Fake_Sheet']

def test_refresh_instructions_are_mode_aware():
    pa = open(os.path.join(ROOT, 'outputs', 'v2-actuals', 'Nova_FPA_Dashboard.html'), encoding='utf-8').read(); pp = open(os.path.join(ROOT, 'outputs', 'v2', 'Nova_FPA_Dashboard.html'), encoding='utf-8').read()
    assert '--out outputs/v2-actuals' in pa and 'Nova_CFO_MIS_Complete_Synthetic_Dataset.xlsx --out' not in pa and 'actuals-only copy' in pa
    assert '--input data/source/Nova_CFO_MIS_Complete_Synthetic_Dataset.xlsx --out outputs/v2' in pp

def test_data_dictionary_documents_every_sheet_present_and_none_absent_in_both_modes():
    for mode, inp in (('budget absent', ABSENT), ('budget present', SRC)):
        undocumented, phantom = _dict_gap(_workbook(inp, os.path.join(TMP, 'dd_' + mode.replace(' ', '_'))))
        assert not undocumented and not phantom, (mode, 'undocumented sheets:', undocumented, 'documented but missing:', phantom)

if __name__ == '__main__':
    for n, f in list(globals().items()):
        if n.startswith('test_'): f(); print('PASS', n)
