import csv, collections, re
from pathlib import Path

def load(path):
    with open(path, newline='', encoding='utf-8-sig') as f:
        return list(csv.DictReader(f))

def sk(row):
    return row.get('Search Key') or f"{row.get('Job Number','')}-{row.get('Question','')}"

def stats(label, path):
    rows = load(path)
    print(f"=== {label} ===")
    print(f"File: {Path(path).name}")
    print(f"Rows: {len(rows)}")
    m = re.match(r'^DWN_NCRDATA_D_(\d{8})_(\d{14})\.csv$', Path(path).name)
    if m:
        print(f"Month start: {m.group(1)} ({'OK' if m.group(1).endswith('01') else 'BAD'})")
        print(f"Generated:   {m.group(2)}")
    dup = collections.Counter(f"{sk(r)}|{r.get('Auditor','')}" for r in rows)
    extra = sum(c-1 for c in dup.values() if c > 1)
    print(f"Dup SearchKey+Auditor groups: {sum(1 for c in dup.values() if c > 1)}, extra rows: {extra}")
    empty_job = sum(1 for r in rows if not (r.get('Job Number') or '').strip())
    print(f"Empty job rows: {empty_job}")
    valid_sow = {
        'Build Services','Build Services - Layer 2 ISP','Build Services - L2D Access',
        'Build Services - L2D Aggregation','Build Services - L2D Transport',
        'Build Services - Fibre Subdivisions','Build Services - M18s','Co-location',
        'Target Audit MDU & ROWs','Target Audit NGA Provisioning','NGA Maintenance'
    }
    bad_sow = collections.Counter(r.get('Statement of Work','') for r in rows if r.get('Statement of Work','') not in valid_sow)
    print(f"Invalid SOW values: {len(bad_sow)} ({dict(bad_sow)})")
    # job 260409000000
    j = [r for r in rows if '260409000000' in (r.get('Job Number') or '')]
    if j:
        qs = {r.get('Question') for r in j}
        print(f"Job 260409000000: {len(j)} rows, {len(qs)} unique questions")
    print()

stats('OLD client file', r'c:\Code\New folder\DWN_NCRDATA_D_20260429_20260604000625.csv')
stats('NEW export', r'c:\Code\New folder\DWN_NCRDATA_D_20260501_20260701103121.csv')
