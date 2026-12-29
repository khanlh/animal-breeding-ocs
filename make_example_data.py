"""Simulate two pig lines (LL, YY) as input for si_cal.py and optiSel_pig.R.

Usage: python3 make_example_data.py [OUTPUT_DIR]     (default: simulated_data)

Every animal, breeding value and genetic parameter is invented. Per line, writes
blup_<line>/ with Ped<line>.ped, dat<line>.dat, blupf90.log and EBV_ACC.xlsx.
EBVs are drawn around the simulated breeding values; BLUPF90 itself is not run.
"""
import sys
from pathlib import Path

import numpy as np
import pandas as pd

TRAITS = ["D105", "BF105", "Loin105", "Live", "BWt", "Wt21"]
BETTER = np.array([-1, -1, 1, 1, 1, 1])            # direction, as in si_cal.py
GENETIC_SD = np.array([4.0, 1.0, 2.0, 0.8, 0.1, 0.4])
CORRELATION = np.array([
    [1.0, 0.1, -0.1, 0.0, -0.2, -0.3],
    [0.1, 1.0, -0.3, 0.0, 0.0, 0.0],
    [-0.1, -0.3, 1.0, 0.0, 0.0, 0.1],
    [0.0, 0.0, 0.0, 1.0, -0.3, -0.1],
    [-0.2, 0.0, 0.0, -0.3, 1.0, 0.4],
    [-0.3, 0.0, 0.1, -0.1, 0.4, 1.0]])
G = CORRELATION * np.outer(GENETIC_SD, GENETIC_SD)
YEARS = range(2020, 2027)
SIRES, DAMS, LITTER = 40, 400, (1, 3)              # parents per year; males, females kept per litter


def simulate(line, seed):
    rng = np.random.default_rng(seed)
    chol = np.linalg.cholesky(G)
    ids, sires, dams, sexes, born, bv = [], [], [], [], [], []

    def add(sire, dam, sex, year, value):
        ids.append(f"SIM{line[0]}{len(ids) + 1:05d}")
        sires.append(sire)
        dams.append(dam)
        sexes.append(sex)
        born.append(pd.Timestamp(year, 1, 1) + pd.Timedelta(days=int(rng.integers(365))))
        bv.append(value)
        return len(ids) - 1

    def select(group, n):
        """Best animals on a noisy index: selection is not perfect."""
        merit = np.array([bv[i] / GENETIC_SD @ BETTER for i in group])
        return [group[i] for i in np.argsort(-(merit + rng.normal(0, 3, len(group))))[:n]]

    males = [add(None, None, "M", YEARS[0], chol @ rng.normal(size=6)) for _ in range(SIRES * 3)]
    females = [add(None, None, "F", YEARS[0], chol @ rng.normal(size=6)) for _ in range(DAMS * 2)]
    for year in YEARS[1:]:
        boars, sows, males, females = select(males, SIRES), select(females, DAMS), [], []
        for d in sows:
            s = boars[rng.integers(len(boars))]
            for sex, size, group in (("M", LITTER[0], males), ("F", LITTER[1], females)):
                for _ in range(size):
                    value = (bv[s] + bv[d]) / 2 + chol @ rng.normal(size=6) * np.sqrt(0.5)
                    group.append(add(s, d, sex, year, value))

    acc = np.clip(rng.normal(0.65, 0.08, (len(ids), 6)), 0.3, 0.9)
    bv = np.array(bv)
    ebv = acc ** 2 * bv + rng.normal(size=bv.shape) * acc * np.sqrt(1 - acc ** 2) * GENETIC_SD
    name = lambda i: "0" if i is None else ids[i]
    ped = [(ids[i], name(sires[i]), name(dams[i]), f"{born[i]:%Y%m%d}", sexes[i]) for i in range(len(ids))]
    return ped, ebv, acc


def main():
    root = Path(sys.argv[1] if len(sys.argv) > 1 else "simulated_data")
    for line, seed in (("LL", 1), ("YY", 2)):
        ped, ebv, acc = simulate(line, seed)
        out = root / f"blup_{line}"
        out.mkdir(parents=True, exist_ok=True)
        (out / f"Ped{line}.ped").write_text("".join(" ".join(r) + "\n" for r in ped))
        # columns: ID, sex, line, contemporary group (YYMM)
        (out / f"dat{line}.dat").write_text("".join(f"{r[0]} {r[4]} {line} {r[3][2:6]}\n" for r in ped))
        (out / "blupf90.log").write_text(
            "Simulated example, not a BLUPF90 run\nGenetic variance(s) for effect 7\n"
            + "".join(" ".join(f"{v:12.5f}" for v in row) + "\n" for row in G))
        table = {"ID": [r[0] for r in ped]}
        table.update({f"EBV_{t}": ebv[:, j].round(4) for j, t in enumerate(TRAITS)})
        table.update({f"ACC_{t}": acc[:, j].round(3) for j, t in enumerate(TRAITS)})
        pd.DataFrame(table).to_excel(out / "EBV_ACC.xlsx", index=False)
        print(f"{out}: {len(ped)} animals")


if __name__ == "__main__":
    main()
