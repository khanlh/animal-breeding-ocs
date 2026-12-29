"""Simulate a small two-breed herd and write example_data.json. All animals are fictional."""
import json
import random
from pathlib import Path

random.seed(2026)
FIRST_YEAR, GENERATIONS = 2021, 6
anc, rows = [], []

for breed in 'LY':
    index, parents, number = {}, None, 0
    for g in range(GENERATIONS):
        last = g == GENERATIONS - 1
        males, females = [], []
        for sex, size, group in (('M', 12, males), ('F', 50 if last else 40, females)):
            for _ in range(size):
                number += 1
                i = f'SIM{breed}{number:04d}'
                if parents:
                    s, d = random.choice(parents[0]), random.choice(parents[1])
                    index[i] = (index[s] + index[d]) / 2 + 1 + random.gauss(0, 7)
                else:
                    s = d = ''
                    index[i] = random.gauss(100, 10)
                anc.append([i, s, d, sex, FIRST_YEAR + g])
                group.append(i)
        parents = males, females
    for i in parents[0]:
        rows.append([i, 'M', breed, 'Boar', 'FARM1', [round(index[i], 1)], None])
    for i in parents[1]:
        rows.append([i, 'F', breed, random.choice(['Sow', 'Gilt']), 'FARM1', [round(index[i], 1)], None])

data = {'name': 'Simulated example', 'cols': ['Index'], 'anc': anc, 'list': rows, 'pedN': len(anc)}
out = Path(__file__).resolve().parent / 'example_data.json'
out.write_text(json.dumps(data, separators=(',', ':')))
print(f'{len(rows)} animals in list, {len(anc)} in pedigree')
