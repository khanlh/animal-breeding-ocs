"""Extract the data embedded in index.html: mating list, index and all known ancestors.

Usage: python3 extract_data.py PEDIGREE.xlsx MATING_LIST.xlsx OUTPUT.json [INDEX_COLUMN]
Then: python3 build.py OUTPUT.json PAGE.html
INDEX_COLUMN defaults to the first pedigree column starting with "Index".
Do not commit the output: it holds real animals.
Needs: pandas, openpyxl
"""
import json
import sys
from pathlib import Path

import pandas as pd

ped_file, list_file, out_file = sys.argv[1:4]
index_col = sys.argv[4] if len(sys.argv) > 4 else None

# 1. Pedigree: ID, Sire, Dam, DOB, Sex, index column, FARM (optional); "." = missing
ped = pd.read_excel(ped_file, dtype=str, keep_default_na=False)
for c in ped.columns:
    ped[c] = ped[c].str.strip()
index_col = index_col or next((c for c in ped.columns if c.lower().startswith('index')), None)
if index_col not in ped.columns:
    sys.exit(f'Index column not found: {index_col}')
rec = {x.ID: x for x in ped.itertuples()}
index = dict(zip(ped.ID, ped[index_col]))

# 2. Mating list: title row, then ID, Sex (Boar/Gilt/Sow), Breed, TB Total
cand = pd.read_excel(list_file, header=1, dtype=str, keep_default_na=False)
cand = cand[cand.ID.str.strip() != '']
missing = [i for i in cand.ID.str.strip() if i not in rec]
if missing:
    sys.exit(f'Not in pedigree: {missing}')

# 3. Trace every ancestor of the listed animals
seen, stack = set(), [i.strip() for i in cand.ID]
while stack:
    i = stack.pop()
    if i in seen or i not in rec:
        continue
    seen.add(i)
    stack += [rec[i].Sire, rec[i].Dam]


def birth_year(v):
    """DOB is an Excel serial number or a date text; '.' gives blank."""
    if v.isdigit():
        return (pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(v))).year
    d = pd.to_datetime(v, errors='coerce')
    return '' if pd.isna(d) else d.year


known = lambda p: p if p in seen else ''
anc = [[x.ID, known(x.Sire), known(x.Dam), x.Sex, birth_year(x.DOB)]
       for x in ped.itertuples() if x.ID in seen]

# 4. Candidates: ID, sex, breed, status, farm, [index], TB Total
rows = []
for x in cand.itertuples():
    i, r, tb = x.ID.strip(), rec[x.ID.strip()], x[4].strip()
    rows.append([i, 'M' if x.Sex.strip() == 'Boar' else 'F', x.Breed.strip(), x.Sex.strip(),
                 getattr(r, 'FARM', '').strip('_') or 'FARM1', [float(index[i])], None if tb == '.' else float(tb)])

data = {'name': Path(list_file).stem, 'cols': [index_col], 'anc': anc, 'list': rows, 'pedN': len(ped)}
with open(out_file, 'w') as f:
    json.dump(data, f, separators=(',', ':'))
print(f'{len(rows)} animals in list, {len(anc)} with ancestors, {len(ped)} in pedigree')
