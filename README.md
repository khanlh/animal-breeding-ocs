# Animal Breeding OCS Workflow

Breeding selection workflow for pigs: **BLUP results → selection index (SI) → optimum contribution selection & mating (OCS, optiSel)**.

| Step | File | Language | Function |
|------|------|----------|----------|
| 1 | `si_cal.py` | Python | Reads EBV/ACC (Excel) and the genetic variance matrix from `blupf90.log`, computes SI, outputs a ranked Excel file + a PDF of EBV trends by birth year |
| 2 | `optiSel_pig.R` | R | Shortlists top-SI sires and dams, optimises contributions under a kinship ceiling (based on Ne), and pairs animals with the lowest parental kinship |
| 3 | `mating_planner/` | HTML/JS | Browser tool for a weekly mating list: picks a boar and two backups per dam, balancing index and kinship. See [its README](mating_planner/README.md) |
| – | `ocs_webtool.py` | Python | Local web interface that calls the two scripts above (no logic is re-implemented) |

![Mating planner: settings and result on the left, the mating list in the middle, details of the selected pair on the right](docs/images/mating_list.png)

*The mating planner with a simulated herd. All figures on this page show invented animals, breed Y.*

## Concepts

Selection has two goals that pull against each other: use the **best** animals, and avoid using animals that are **too closely related**. The workflow handles them in this order:

```mermaid
flowchart LR
    A[EBVs from BLUP] --> B[Selection index<br>one score per animal]
    P[Pedigree] --> K[Kinship<br>between animals]
    B --> C[Optimum contributions<br>how much to use each boar]
    K --> C
    C --> D[Mate allocation<br>which boar for which dam]
    K --> D
```

### Glossary

| Term | Meaning |
|---|---|
| **EBV** | Estimated breeding value: the genetic merit of an animal for one trait, estimated by BLUP from its own records and those of its relatives |
| **ACC** | Accuracy of an EBV, from 0 to 1. Higher means more information behind it |
| **SI** | Selection index: several EBVs combined into one score |
| **Kinship** | Probability that a gene drawn at random from each of two animals is identical because it comes from a common ancestor |
| **F** | Inbreeding coefficient of an animal. It equals the kinship of its parents |
| **Ne** | Effective population size: a small Ne means kinship and inbreeding build up quickly |
| **OCS** | Optimum contribution selection: decides how much each animal is used, balancing merit and kinship |

### 1. Selection index: one score per animal

Traits have different units, so `si_cal.py` first divides each EBV by the genetic standard deviation of its trait. It then adds them up with a weight and a direction (+1 if higher is better, −1 if lower is better):

```math
SI_{raw} = \sum_t w_t \, d_t \, \frac{EBV_t}{\sigma_{g,t}}
\qquad
SI_{100} = 100 + 10 \, \frac{SI_{raw} - \text{mean of the reference group}}{\text{SD}}
```

So 100 is the average of the reference group, and 110 is one standard deviation better. The expected index of a litter is the mean of its two parents.

### 2. Kinship and inbreeding: how related two animals are

If two parents share ancestors, their offspring can inherit the same gene copy from both sides. The offspring's F equals the kinship of the parents. For parents that are not inbred and have no other common ancestors:

| Mating | Offspring F |
|---|---|
| Full sibs, or parent × offspring | 25% |
| Half sibs | 12.5% |
| First cousins | 6.25% (default F limit in the planner) |

In the map below, each row is a boar and each column a dam. Darker means more related. Yellow dots are the chosen matings: they avoid the dark cells.

![Kinship map of boars and dams, with chosen matings marked by yellow dots on light cells](docs/images/kinship_map.png)

### 3. Optimum contributions: how much to use each boar

Using only the top boars gives the highest index now, but the next generation is then closely related. OCS finds the highest mean index while mean kinship stays under a ceiling, set by the target Ne:

```math
\Delta C = \frac{1}{2 N_e}
\qquad
C_{ceiling} = 1 - (1 - C_{now}) \, (1 - \Delta C)
```

Ne = 50 lets kinship rise by 1% per generation. A higher Ne is stricter.

![Curve of mean offspring index against mean kinship, with the plan where the curve meets the Ne 50 ceiling](docs/images/tradeoff_curve.png)

- **Blue curve:** the best index possible at each level of kinship. Moving right gains index but adds kinship.
- **Dashed line:** the ceiling for Ne = 50. The plan (red) sits where it meets the curve.
- **Grey point:** using every boar equally. The plan has a higher index *and* lower kinship.

The result is a number of matings per boar. A high index earns more matings, but so does being less related to the herd: below, SIMY0270 gets 7 matings with an average index, while SIMY0264 gets 3 with a higher one.

![Table of boars with index, inbreeding and number of matings](docs/images/boar_use.png)

### 4. Mate allocation: which boar for which dam

OCS says how often to use each boar, not on which dam. The Hungarian algorithm then finds the set of pairs with the lowest total kinship, while keeping those numbers. This does not change the mean index; it only lowers the inbreeding of the litters.

![Scatter plot of offspring index and inbreeding for all possible pairs, with chosen pairs below the 6.25 percent limit](docs/images/pairs_index_vs_inbreeding.png)

Each dot is a possible pair. The chosen pairs (blue) all stay below the F limit. Here the mean offspring F is 3.69%, against 7.25% with random mating.

### Kinship ceiling or F limit?

They work on different time scales. The **kinship ceiling** protects the whole population over generations, because it limits how related all selected parents are. The **F limit** protects the litters born now, because it applies to each pair. Pairing distant relatives lowers F today, but it does not replace the ceiling: if few boars are used, later matings will be between relatives anyway.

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

The repo includes simulated input for two lines in `simulated_data/`, so the commands below run as they are. To create the same data again, run `python make_example_data.py`.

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

Output of the commands above on the herd in `simulated_data/`, with optiSel 2.1.0: candidates born in 2026, 40 sires, 400 dams, target Ne 50, 1–30 matings per sire. **All animals and values are invented**; they show what the workflow does, not the performance of any real herd.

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

See `simulated_data/blup_LL/` for an example of each file (10,520 simulated animals per line).

- `EBV_ACC.xlsx`: columns `ID`, `EBV_<trait>`, `ACC_<trait>`
- `blupf90.log`: contains "Genetic variance(s) for effect N"
- `.dat` file: no header, ID in column 1, first 2 characters of column 4 = birth year (YY)
- Pedigree file: no header — `ID Sire Dam BirthDate(YYYYMMDD) Sex(F/M)`

> Only simulated data is in the repo. Real data (pedigree, EBVs, etc.) is **not** committed (see `.gitignore`).

## License

MIT
