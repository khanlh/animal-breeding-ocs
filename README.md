# Animal Breeding OCS Workflow

Breeding selection workflow for pigs: **BLUP results → selection index (SI) → optimum contribution selection & mating (OCS, optiSel)**.

| Step | File | Language | Function |
|------|------|----------|----------|
| 1 | `si_cal.py` | Python | Reads EBV/ACC (Excel) and the genetic variance matrix from `blupf90.log`, computes SI, outputs a ranked Excel file + a PDF of EBV trends by birth year |
| 2 | `optiSel_pig.R` | R | Shortlists top-SI sires and dams, optimises contributions under a kinship ceiling (based on Ne), and pairs animals with the lowest parental kinship |
| 3 | `mating_planner/` | HTML/JS | Browser tool for a weekly mating list: picks a boar and two backups per dam, balancing index and kinship. See [its README](mating_planner/README.md) |
| – | `ocs_webtool.py` | Python | Local web interface that calls the two scripts above (no logic is re-implemented) |

## Installation

```bash
# Python
pip install -r requirements.txt

# R (one-time)
Rscript -e 'install.packages(c("optiSel","dplyr","readxl","clue"))'
```

## Usage

### Web tool (recommended)

```bash
python ocs_webtool.py
```
The browser opens `http://127.0.0.1:8765`. Keep all 3 files in the same folder, or use `--scripts-dir`, `--si-script`, `--ocs-script`.

### Command line

Step 0 – simulated input, to try the workflow without real data (writes `simulated_data/`):
```bash
python make_example_data.py
```

Step 1 – selection index:
```bash
python si_cal.py --base-dir simulated_data/blup_LL \
    --dat-file datLL.dat --genetic-effect 7 \
    --ref-min-year 2025 --sd-mode genetic
```

Step 2 – OCS:
```bash
Rscript optiSel_pig.R --input-dir simulated_data/blup_LL \
    --ped-file PedLL.ped --si-file EBV_ACC_SI.xlsx \
    --sires 40 --dams 400 --birth-year 2026
```

Repeat with `YY` for the second line. Add trait weights with, for example, `--weights D105=2,Live=1.5`.

For all options: `python si_cal.py --help`, `Rscript optiSel_pig.R --help`.

## Example results (simulated data)

Output of the commands above on the herd from `make_example_data.py`, with optiSel 2.1.0: candidates born in 2026, 40 sires, 400 dams, target Ne 50, 1–30 matings per sire. **All animals and values are invented**; they show what the workflow does, not the performance of any real herd.

| | LL | YY |
|---|---|---|
| Candidates (males / females) | 400 / 1,200 | 400 / 1,200 |
| Mean SI of the shortlist (males / females) | 112.8 / 108.0 | 112.5 / 108.7 |
| Expected mean SI of offspring | 112.0 | 112.4 |
| Mean kinship of the shortlist | 0.0273 | 0.0244 |
| Expected mean kinship (ceiling) | 0.0355 (0.0371) | 0.0322 (0.0341) |
| Mean kinship of assigned pairs | 0.0099 | 0.0092 |
| Same, with random assignment | 0.0265 | 0.0239 |

## Input data

- `EBV_ACC.xlsx`: columns `ID`, `EBV_<trait>`, `ACC_<trait>`
- `blupf90.log`: contains "Genetic variance(s) for effect N"
- `.dat` file: no header, ID in column 1, first 2 characters of column 4 = birth year (YY)
- Pedigree file: no header — `ID Sire Dam BirthDate(YYYYMMDD) Sex(F/M)`

> Real data (pedigree, EBVs, etc.) is **not** committed to the repo (see `.gitignore`).

## License

MIT
